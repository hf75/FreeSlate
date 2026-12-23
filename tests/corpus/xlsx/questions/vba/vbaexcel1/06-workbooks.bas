' Workbooks: opened, made, saved, closed; what they say of themselves.
'== Module1
Option Explicit

Private Function Folder() As String
    Folder = Environ$("TEMP") & "\"
End Function

' A path without the folder of this machine.
Private Function Plain(ByVal path As String) As String
    Plain = Replace(path, Folder(), "~\", , , vbTextCompare)
    If Plain = path Then Plain = Mid$(path, InStrRev(path, "\") + 1)
End Function

Private Sub Remove(ByVal name As String)
    If Dir$(Folder() & name) <> "" Then Kill Folder() & name
End Sub

Public Function Itself() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = ThisWorkbook.Name: P r
    r = Empty: r = ThisWorkbook.FullName = ThisWorkbook.Path & "\" & ThisWorkbook.Name: P r
    r = Empty: r = ThisWorkbook.FileFormat: P r
    r = Empty: r = ThisWorkbook.CodeName: P r
    r = Empty: r = ThisWorkbook.HasVBProject: P r
    r = Empty: r = ThisWorkbook.HasPassword: P r
    r = Empty: r = ThisWorkbook.ReadOnly: P r
    r = Empty: r = ThisWorkbook.ReadOnlyRecommended: P r
    r = Empty: r = ThisWorkbook.CreateBackup: P r
    r = Empty: r = ThisWorkbook.Date1904: P r
    r = Empty: r = ThisWorkbook.PrecisionAsDisplayed: P r
    r = Empty: r = ThisWorkbook.IsAddin: P r
    r = Empty: r = ThisWorkbook.IsInplace: P r
    r = Empty: r = ThisWorkbook.MultiUserEditing: P r
    r = Empty: r = ThisWorkbook.ProtectStructure: P r
    r = Empty: r = ThisWorkbook.ProtectWindows: P r
    r = Empty: r = ThisWorkbook.SaveLinkValues: P r
    r = Empty: r = ThisWorkbook.UpdateLinks: P r
    r = Empty: r = ThisWorkbook.UpdateRemoteReferences: P r
    r = Empty: r = ThisWorkbook.CalculationVersion: P r
    r = Empty: r = ThisWorkbook.AutoUpdateFrequency: P r
    r = Empty: r = ThisWorkbook.AutoUpdateSaveChanges: P r
    r = Empty: r = ThisWorkbook.ConflictResolution: P r
    r = Empty: r = ThisWorkbook.ChangeHistoryDuration: P r
    r = Empty: r = ThisWorkbook.DisplayDrawingObjects: P r
    r = Empty: r = ThisWorkbook.EnableAutoRecover: P r
    r = Empty: r = ThisWorkbook.CheckCompatibility: P r
    r = Empty: r = ThisWorkbook.Excel8CompatibilityMode: P r
    r = Empty: r = ThisWorkbook.Final: P r
    r = Empty: r = ThisWorkbook.ForceFullCalculation: P r
    r = Empty: r = ThisWorkbook.ConnectionsDisabled: P r
    r = Empty: r = ThisWorkbook.InactiveListBorderVisible: P r
    r = Empty: r = ThisWorkbook.DisplayInkComments: P r
    r = Empty: r = ThisWorkbook.KeepChangeHistory: P r
    r = Empty: r = ThisWorkbook.HighlightChangesOnScreen: P r
    r = Empty: r = ThisWorkbook.ListChangesOnNewSheet: P r
    r = Empty: r = ThisWorkbook.PersonalViewListSettings: P r
    r = Empty: r = ThisWorkbook.PersonalViewPrintSettings: P r
    r = Empty: r = ThisWorkbook.RemovePersonalInformation: P r
    r = Empty: r = ThisWorkbook.RevisionNumber: P r
    r = Empty: r = ThisWorkbook.ShowConflictHistory: P r
    r = Empty: r = ThisWorkbook.ShowPivotChartActiveFields: P r
    r = Empty: r = ThisWorkbook.ShowPivotTableFieldList: P r
    r = Empty: r = ThisWorkbook.TemplateRemoveExtData: P r
    r = Empty: r = ThisWorkbook.VBASigned: P r
    r = Empty: r = ThisWorkbook.WriteReserved: P r
    r = Empty: r = ThisWorkbook.AccuracyVersion: P r
    r = Empty: r = ThisWorkbook.CompatibilityVersion: P r
    r = Empty: r = ThisWorkbook.CaseSensitive: P r
    r = Empty: r = ThisWorkbook.UseWholeCellCriteria: P r
    r = Empty: r = ThisWorkbook.UseWildcards: P r
    r = Empty: r = ThisWorkbook.ChartDataPointTrack: P r
    r = Empty: r = ThisWorkbook.DoNotPromptForConvert: P r
    r = Empty: r = ThisWorkbook.EncryptionProvider: P r
    r = Empty: r = ThisWorkbook.EnvelopeVisible: P r
    r = Empty: r = ThisWorkbook.Password: P r
    r = Empty: r = ThisWorkbook.WritePassword: P r
    r = Empty: r = ThisWorkbook.PasswordEncryptionAlgorithm: P r
    r = Empty: r = ThisWorkbook.PasswordEncryptionFileProperties: P r
    r = Empty: r = ThisWorkbook.PasswordEncryptionKeyLength: P r
    r = Empty: r = ThisWorkbook.PasswordEncryptionProvider: P r
    r = Empty: r = ThisWorkbook.DefaultTableStyle: P r
    r = Empty: r = ThisWorkbook.DefaultPivotTableStyle: P r
    r = Empty: r = ThisWorkbook.DefaultSlicerStyle: P r
    r = Empty: r = ThisWorkbook.DefaultTimelineStyle: P r
    r = Empty: r = ThisWorkbook.AcceptLabelsInFormulas: P r
    r = Empty: r = ThisWorkbook.HasMailer: P r
    r = Empty: r = ThisWorkbook.HasRoutingSlip: P r
    r = Empty: r = ThisWorkbook.Routed: P r
    r = Empty: r = ThisWorkbook.UserControl: P r
    r = Empty: r = ThisWorkbook.OnSave: P r
    r = Empty: r = ThisWorkbook.OnSheetActivate: P r
    r = Empty: r = ThisWorkbook.AutoSaveOn: P r
    r = Empty: r = ThisWorkbook.CanCheckIn: P r
    r = Empty: r = ThisWorkbook.ActiveSheet.Name: P r
    r = Empty: r = ThisWorkbook.ActiveChart Is Nothing: P r
    r = Empty: r = ThisWorkbook.Colors(3): P r
    r = Empty: r = UBound(ThisWorkbook.Colors): P r
    r = Empty: r = ThisWorkbook.Colors(57): P r
    r = Empty: r = ThisWorkbook.Colors(0): P r
    r = Empty: r = ThisWorkbook.LinkSources: P r
    r = Empty: r = ThisWorkbook.LinkSources(xlExcelLinks): P r
    r = Empty: r = ThisWorkbook.Windows.Count: P r
    r = Empty: r = ThisWorkbook.PythonRuntime: P r
    Itself = Done()
End Function

Public Function Added() As String
    Dim r As Variant
    On Error Resume Next
    Dim w As Workbook
    Set w = Workbooks.Add
    P w Is ActiveWorkbook
    P w.Path
    P w.Name = w.FullName
    P Left$(w.Name, 5)
    P w.Sheets.Count
    P w.Sheets(1).Name
    P w.Saved
    P w.FileFormat
    P w.HasVBProject
    P Workbooks(w.Name) Is w
    P Workbooks(Workbooks.Count) Is w
    w.Sheets(1).Range("A1").Value = 1
    P w.Saved
    w.Saved = True
    P w.Saved
    r = Empty: r = w.Sheets(1).Range("A1").Value: P r
    P w.Saved
    w.Sheets(1).Range("A1").Select
    P w.Saved
    w.Sheets(1).Range("B1").Font.Bold = True
    P w.Saved
    w.Saved = True
    w.Sheets.Add
    P w.Saved
    w.Saved = True
    w.Names.Add "x", "=1"
    P w.Saved
    w.Saved = True
    ActiveWindow.DisplayGridlines = False
    P w.Saved
    w.Close False
    P ActiveWorkbook Is ThisWorkbook
    r = Empty: r = w.Name: P r
    Added = Done()
End Function

Public Function AddedOfKinds() As String
    On Error Resume Next
    Dim w As Workbook
    Set w = Workbooks.Add(xlWBATWorksheet)
    P w.Sheets.Count & TypeName(w.Sheets(1)) & w.Sheets(1).Type
    w.Close False
    Set w = Workbooks.Add(xlWBATChart)
    P w.Sheets.Count & TypeName(w.Sheets(1)) & w.Sheets(1).Type
    w.Close False
    Set w = Workbooks.Add(xlWBATExcel4MacroSheet)
    P w.Sheets.Count & TypeName(w.Sheets(1)) & w.Sheets(1).Type
    w.Close False
    Set w = Nothing
    Set w = Workbooks.Add("C:\nothing at all.xltx")
    P w Is Nothing
    Set w = Workbooks.Add(77)
    P w Is Nothing
    P Workbooks.Count
    AddedOfKinds = Done()
End Function

Public Function SavedAs() As String
    On Error Resume Next
    Dim w As Workbook
    Remove "freeslate-a.xlsx"
    Remove "freeslate-b.xlsb"
    Remove "freeslate-c.csv"
    Set w = Workbooks.Add
    w.Sheets(1).Range("A1").Value = 5
    w.Sheets(1).Range("A2").Formula = "=A1*2"
    w.SaveAs Folder() & "freeslate-a": P 0
    P w.Name
    P Plain(w.FullName)
    P w.FileFormat
    P w.Saved
    P w.Path & "\" = Folder()
    P Dir$(Folder() & "freeslate-a.xlsx")
    w.Sheets(1).Range("A1").Value = 6
    P w.Saved
    w.Save: P 0
    P w.Saved
    w.SaveAs Folder() & "freeslate-b.xlsb", xlExcel12: P 0
    P w.Name & w.FileFormat
    w.SaveAs Filename:=Folder() & "freeslate-c.csv", FileFormat:=xlCSV: P 0
    P w.Name & w.FileFormat
    P w.Sheets(1).Name
    P w.Sheets.Count
    w.SaveAs Folder() & "freeslate-d.xlsx", 12345: P 0
    P w.Name
    w.SaveAs "Z:\no such folder\x.xlsx": P 0
    P w.Name
    w.SaveAs Folder() & "freeslate-d.xls", xlOpenXMLWorkbook: P 0
    P Dir$(Folder() & "freeslate-d.xls")
    P w.Name
    w.Close False
    Remove "freeslate-d.xls"
    Remove "freeslate-a.xlsx"
    Remove "freeslate-b.xlsb"
    Remove "freeslate-c.csv"
    SavedAs = Done()
End Function

Public Function Opened() As String
    On Error Resume Next
    Dim w As Workbook, v As Workbook, i As Integer
    Remove "freeslate-a.xlsx"
    Set w = Workbooks.Add
    w.Sheets(1).Range("A1").Value = 5
    w.Sheets(1).Name = "Data"
    w.SaveAs Folder() & "freeslate-a.xlsx"
    w.Close
    P Workbooks.Count
    Set w = Workbooks.Open(Folder() & "freeslate-a.xlsx")
    P w.Name & w.Saved & w.ReadOnly
    P ActiveWorkbook Is w
    P w.Sheets("Data").Range("A1").Value
    Set v = Workbooks.Open(Folder() & "freeslate-a.xlsx")
    P v Is w
    P Workbooks.Count
    w.Sheets(1).Range("A1").Value = 6
    w.Close True
    Set w = Workbooks.Open(Filename:=Folder() & "freeslate-a.xlsx", ReadOnly:=True)
    P w.ReadOnly & w.Sheets(1).Range("A1").Value
    P w.Saved
    w.Sheets(1).Range("A1").Value = 7
    w.Save: P 0
    P w.Saved
    w.Close SaveChanges:=False
    Set w = Nothing
    Set w = Workbooks.Open(Folder() & "freeslate-none.xlsx")
    P w Is Nothing
    Set w = GetObject(Folder() & "freeslate-a.xlsx")
    P TypeName(w)
    P w.Sheets(1).Range("A1").Value
    P w.Windows(1).Visible
    P ActiveWorkbook Is w
    w.Close False
    Remove "freeslate-a.xlsx"
    Opened = Done()
End Function

Public Function Closed() As String
    Dim r As Variant
    On Error Resume Next
    Dim w As Workbook, n As Long
    n = Workbooks.Count
    Remove "freeslate-a.xlsx"
    Set w = Workbooks.Add
    w.Sheets(1).Range("A1").Value = 5
    w.Close True, Folder() & "freeslate-a.xlsx": P 0
    P Dir$(Folder() & "freeslate-a.xlsx")
    P Workbooks.Count - n
    r = Empty: r = w.Name: P r
    r = Empty: r = w.Sheets.Count: P r
    Set w = Workbooks.Open(Folder() & "freeslate-a.xlsx")
    r = Empty: r = w.Sheets(1).Range("A1").Value: P r
    Workbooks("freeslate-a.xlsx").Close: P 0
    P Workbooks.Count - n
    Workbooks("freeslate-a.xlsx").Close: P 0
    Remove "freeslate-a.xlsx"
    Closed = Done()
End Function

Public Function CopySaved() As String
    On Error Resume Next
    Dim w As Workbook
    Remove "freeslate-copy.xlsx"
    Set w = Workbooks.Add
    w.Sheets(1).Range("A1").Value = 5
    w.SaveCopyAs Folder() & "freeslate-copy.xlsx": P 0
    P w.Saved
    P w.Path = ""
    P Dir$(Folder() & "freeslate-copy.xlsx")
    w.Close False
    Set w = Workbooks.Open(Folder() & "freeslate-copy.xlsx")
    P w.Sheets(1).Range("A1").Value
    w.Close False
    Remove "freeslate-copy.xlsx"
    CopySaved = Done()
End Function

Public Function TextOpened() As String
    On Error Resume Next
    Dim f As Integer, w As Workbook, i As Integer, j As Integer, s As String
    f = FreeFile
    Open Folder() & "freeslate-t.txt" For Output As #f
    Print #f, "name;amount;day"
    Print #f, "ab;1,5;01.02.2020"
    Print #f, """x;y"";007;3.4"
    Close #f
    Workbooks.OpenText Filename:=Folder() & "freeslate-t.txt", DataType:=xlDelimited, Semicolon:=True, Comma:=False, Tab:=False: P 0
    P ActiveWorkbook.Name
    P ActiveSheet.Name
    P ActiveSheet.UsedRange.Address
    For i = 1 To 3
        For j = 1 To 3
            P ActiveSheet.Cells(i, j).Value
        Next
    Next
    P ActiveWorkbook.FileFormat
    P ActiveWorkbook.Saved
    ActiveWorkbook.Close False
    Workbooks.OpenText Folder() & "freeslate-t.txt", , 2, xlDelimited, , , False, True, , , , , Array(Array(1, xlTextFormat), Array(2, xlTextFormat), Array(3, xlSkipColumn)): P 0
    P ActiveSheet.UsedRange.Address
    For i = 1 To 2
        For j = 1 To 2
            P ActiveSheet.Cells(i, j).Value
        Next
    Next
    ActiveWorkbook.Close False
    Workbooks.OpenText Folder() & "freeslate-t.txt", DataType:=xlFixedWidth, FieldInfo:=Array(Array(0, 1), Array(3, 1)): P 0
    P ActiveSheet.UsedRange.Address
    P ActiveSheet.Range("A2").Value
    P ActiveSheet.Range("B2").Value
    ActiveWorkbook.Close False
    Set w = Workbooks.Open(Folder() & "freeslate-t.txt", Format:=4)
    P w.Sheets(1).UsedRange.Address
    w.Close False
    Set w = Workbooks.Open(Folder() & "freeslate-t.txt", Format:=6, Delimiter:=";")
    P w.Sheets(1).UsedRange.Address
    w.Close False
    Kill Folder() & "freeslate-t.txt"
    TextOpened = Done()
End Function

Public Function CsvOpened() As String
    On Error Resume Next
    Dim f As Integer, w As Workbook
    f = FreeFile
    Open Folder() & "freeslate-t.csv" For Output As #f
    Print #f, "a,b;c"
    Print #f, "1.5,2;3"
    Print #f, "1/2/2020,x;01.02.2020"
    Close #f
    Set w = Workbooks.Open(Folder() & "freeslate-t.csv")
    P w.Sheets(1).UsedRange.Address
    P w.Sheets(1).Range("A2").Value
    P w.Sheets(1).Range("B2").Value
    P w.Sheets(1).Range("A3").Value
    P w.Sheets(1).Range("B3").Value
    P w.FileFormat
    w.Close False
    Set w = Workbooks.Open(Folder() & "freeslate-t.csv", Local:=True)
    P w.Sheets(1).UsedRange.Address
    P w.Sheets(1).Range("A2").Value
    P w.Sheets(1).Range("B2").Value
    P w.Sheets(1).Range("B3").Value
    w.Close False
    Kill Folder() & "freeslate-t.csv"
    CsvOpened = Done()
End Function

Public Function Passwords() As String
    On Error Resume Next
    Dim w As Workbook
    Remove "freeslate-p.xlsx"
    Set w = Workbooks.Add
    w.Sheets(1).Range("A1").Value = 5
    w.SaveAs Folder() & "freeslate-p.xlsx", Password:="open", WriteResPassword:="write": P 0
    P w.HasPassword
    P w.WriteReserved
    P w.Password
    P w.WritePassword
    w.Close False
    Set w = Nothing
    Set w = Workbooks.Open(Folder() & "freeslate-p.xlsx", Password:="wrong")
    P w Is Nothing
    Set w = Workbooks.Open(Folder() & "freeslate-p.xlsx", Password:="open", WriteResPassword:="write")
    P w.Sheets(1).Range("A1").Value
    P w.ReadOnly
    w.Close False
    Remove "freeslate-p.xlsx"
    Passwords = Done()
End Function

Public Function Protected() As String
    On Error Resume Next
    Dim w As Workbook
    Set w = Workbooks.Add
    w.Protect "x", True, False: P 0
    P w.ProtectStructure & w.ProtectWindows
    w.Sheets.Add: P 0
    w.Sheets(1).Name = "y": P 0
    w.Sheets(1).Delete: P 0
    w.Sheets(1).Move: P 0
    w.Sheets(1).Visible = False: P 0
    P w.Sheets.Count
    w.Unprotect "wrong": P 0
    P w.ProtectStructure
    w.Unprotect "x": P 0
    P w.ProtectStructure
    w.Protect: P 0
    P w.ProtectStructure & w.ProtectWindows
    w.Unprotect: P 0
    P w.ProtectStructure
    w.Close False
    Protected = Done()
End Function

Public Function Changed() As String
    On Error Resume Next
    Dim w As Workbook
    Set w = Workbooks.Add
    w.Date1904 = True: P 0
    P w.Date1904
    w.PrecisionAsDisplayed = True: P 0
    P w.PrecisionAsDisplayed
    w.IsAddin = True: P 0
    P w.IsAddin
    P w.Windows(1).Visible
    P ActiveWorkbook Is w
    w.IsAddin = False
    w.Colors(3) = RGB(1, 2, 3): P 0
    P w.Colors(3)
    w.ResetColors: P 0
    P w.Colors(3)
    w.UpdateRemoteReferences = False: P 0
    P w.UpdateRemoteReferences
    w.SaveLinkValues = False: P 0
    P w.SaveLinkValues
    w.UpdateLinks = xlUpdateLinksNever: P 0
    P w.UpdateLinks
    w.ForceFullCalculation = True: P 0
    P w.ForceFullCalculation
    w.DisplayDrawingObjects = xlHide: P 0
    P w.DisplayDrawingObjects
    w.DefaultTableStyle = "TableStyleLight1": P 0
    P w.DefaultTableStyle
    w.CheckCompatibility = True: P 0
    P w.CheckCompatibility
    w.RemovePersonalInformation = True: P 0
    P w.RemovePersonalInformation
    w.EnableAutoRecover = False: P 0
    P w.EnableAutoRecover
    w.Final = True: P 0
    P w.Final
    w.Title = "t": P 0
    P w.Title
    w.Subject = "s": P 0
    P w.Subject
    w.Author = "a": P 0
    P w.Author
    w.Keywords = "k": P 0
    P w.Keywords
    w.Comments = "c": P 0
    P w.Comments
    w.Close False
    Changed = Done()
End Function

Public Function Properties() As String
    Dim r As Variant
    On Error Resume Next
    Dim w As Workbook, i As Integer, s As String, o As Object
    Set w = Workbooks.Add
    Set o = w.BuiltinDocumentProperties
    P o.Count
    For i = 1 To o.Count
        s = s & o(i).Name & ":" & o(i).Type & ";"
    Next
    P s
    o("Title") = "Report": P 0
    P o("Title").Value
    P o("Title")
    P o(1).Name
    P w.Title
    o("Category").Value = "c": P 0
    P o("Category").Value
    P o("Title").LinkToContent
    r = Empty: r = o("Title").LinkSource: P r
    r = Empty: r = o("Nothing").Value: P r
    r = Empty: r = o("Last Print Date").Value: P r
    r = Empty: r = o("Number of Pages").Value: P r
    P TypeName(o("Creation Date").Value)
    r = Empty: r = o("Revision Number").Value: P r
    r = Empty: r = o("Application Name").Value: P r
    r = Empty: r = o("Security").Value: P r
    r = Empty: r = o("Number of Slides").Value: P r
    w.Close False
    Properties = Done()
End Function

Public Function OwnProperties() As String
    Dim r As Variant
    On Error Resume Next
    Dim w As Workbook, o As Object, x As Object
    Set w = Workbooks.Add
    w.Names.Add "place", "=Tabelle1!$A$1"
    Set o = w.CustomDocumentProperties
    P o.Count
    o.Add "Client", False, msoPropertyTypeString, "Smith": P 0
    o.Add Name:="Number", LinkToContent:=False, Type:=msoPropertyTypeNumber, Value:=5: P 0
    o.Add "Share", False, msoPropertyTypeFloat, 0.25: P 0
    o.Add "Done", False, msoPropertyTypeBoolean, True: P 0
    o.Add "Day", False, msoPropertyTypeDate, DateSerial(2020, 1, 2): P 0
    P o.Count
    P o("Client").Value & o("Client").Type & o("client").Name
    P o("Number").Value
    P o("Share").Value
    P o("Done").Value
    P o("Day").Value
    o.Add "Client", False, msoPropertyTypeString, "Again": P 0
    P o.Count
    o("Client").Value = "Jones": P 0
    P o("Client").Value
    o("Number").Value = "abc": P 0
    P o("Number").Value
    o("Number").Type = msoPropertyTypeString: P 0
    P o("Number").Type
    o("Client").Name = "Customer": P 0
    P o("Customer").Value
    o("Customer").Delete: P 0
    r = Empty: r = o("Customer").Value: P r
    P o.Count
    r = Empty: r = o(99).Name: P r
    r = Empty: r = o(0).Name: P r
    For Each x In o
        P x.Name
    Next
    P w.Saved
    o.Add "Linked", True, msoPropertyTypeString, , "place": P 0
    r = Empty: r = o("Linked").LinkToContent: P r
    r = Empty: r = o("Linked").LinkSource: P r
    r = Empty: r = TypeName(o.Parent): P r
    w.Close False
    OwnProperties = Done()
End Function

Public Function Selected() As String
    On Error Resume Next
    Dim w As Workbook
    Set w = Workbooks.Add
    w.Activate: P 0
    P ActiveWorkbook Is w
    ThisWorkbook.Activate: P 0
    P ActiveWorkbook Is ThisWorkbook
    P ActiveSheet.Name
    w.Sheets(1).Select: P 0
    P ActiveWorkbook Is ThisWorkbook
    w.Sheets(1).Range("B2").Select: P 0
    w.Sheets(1).Activate: P 0
    P ActiveWorkbook Is w
    P Range("A1").Parent.Parent Is w
    w.Sheets(1).Range("B2").Select: P 0
    P ActiveCell.Address
    P Selection.Parent.Parent Is w
    w.Close False
    P ActiveWorkbook Is ThisWorkbook
    Selected = Done()
End Function

Public Function AllClosed() As String
    On Error Resume Next
    Dim n As Long
    n = Workbooks.Count
    Workbooks.Add
    Workbooks.Add
    P Workbooks.Count - n
    Workbooks(Workbooks.Count).Close False
    P Workbooks.Count - n
    Workbooks(Workbooks.Count).Close SaveChanges:=False
    P Workbooks.Count - n
    AllClosed = Done()
End Function
