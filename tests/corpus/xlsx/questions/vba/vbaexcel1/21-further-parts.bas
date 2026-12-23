' What was open after the questions before: sheets and workbooks of other kinds, values of formulas as arrays, long texts, empty results, the smallest parts of a workbook.
'== ThisWorkbook
Option Explicit
Private Sub Workbook_NewSheet(ByVal Sh As Object)
    If watching Then Note "new " & TypeName(Sh)
End Sub

Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    If watching Then Note "activate " & TypeName(Sh)
End Sub

Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
    If watching Then Note "deactivate " & TypeName(Sh)
End Sub

Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    If watching Then Note "select " & Target.Address(0, 0)
End Sub

Private Sub Workbook_SheetCalculate(ByVal Sh As Object)
    If watching Then Note "calculate " & Sh.Index
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    If watching Then Note "change " & Target.Address(0, 0)
End Sub

'== Module1
Option Explicit
Public watching As Boolean
Private notes As String

Public Sub Note(ByVal text As String)
    notes = notes & text & ";"
End Sub

Private Function Noted() As String
    Noted = notes
    If Len(notes) = 0 Then Noted = "nothing"
    notes = ""
End Function

Public Function ConvertedLater() As String
    Dim r As Variant
    On Error Resume Next
    Sheet1.Activate
    Sheet1.Range("C3").Select
    r = Empty: r = Application.ConvertFormula("=A1", xlA1, xlR1C1): P r
    r = Empty: r = Application.ConvertFormula("=R[1]C[1]", xlR1C1, xlA1): P r
    r = Empty: r = Application.ConvertFormula("=A1", xlA1, xlR1C1, , Sheet1.Range("B2")): P r
    r = Empty: r = Application.ConvertFormula("=A1", xlA1, 5): P r
    r = Empty: r = Application.ConvertFormula("=A1", 7, xlR1C1): P r
    r = Empty: r = Application.ConvertFormula("=A1", xlA1, xlA1, xlAbsolute): P r
    r = Empty: r = Application.ConvertFormula("A1", xlA1, xlR1C1): P r
    r = Empty: r = Application.ConvertFormula("=A1", xlA1, , xlRelRowAbsColumn): P r
    r = Empty: r = Application.ConvertFormula("=A1", xlA1, xlA1, 9): P r
    Sheet1.Range("A1").Select
    ConvertedLater = Done()
End Function

Public Function LookedUpLater() As String
    On Error Resume Next
    Dim v As Variant
    Range("A1:C1").Value = Array("k", "x", "y")
    Range("A2:C2").Value = Array("ab", 1, 10)
    Range("A3:C3").Value = Array("cd", 2, 20)
    Range("A4:C4").Value = Array("ef", 3, 30)
    v = Application.VLookup("cd", Range("A2:C4"), Array(2, 3), False)
    P TypeName(v)
    P v
    v = Application.VLookup(Array("ab", "ef"), Range("A2:C4"), 2, False)
    P TypeName(v)
    P v
    v = Application.Index(Range("A1:C4"), 0, 2)
    P TypeName(v)
    v = Application.Index(Range("A1:C4").Value, 0, 2)
    P TypeName(v)
    P UBound(v, 2)
    P v(3, 1)
    v = Application.Index(Range("A1:C4").Value, 3, 0)
    P TypeName(v)
    P v(2)
    v = Application.Index(Range("A1:C4").Value, Array(2, 3), Array(1, 3))
    P TypeName(v)
    P v
    v = Application.Index(Range("A1:C4").Value, Application.Transpose(Array(2, 3)), Array(1, 3))
    P TypeName(v)
    P UBound(v, 1) & " " & UBound(v, 2)
    P v(2, 2)
    v = Application.Match(Array("cd", "zz"), Range("A1:A4"), 0)
    P TypeName(v)
    P v
    v = WorksheetFunction.Match(Array("cd", "ab"), Range("A1:A4"), 0)
    P TypeName(v)
    v = Application.SumIf(Range("A1:A4"), Array("ab", "cd"), Range("B1:B4"))
    P TypeName(v)
    P v
    v = Application.CountIf(Range("A1:A4"), Array("ab", "cd"))
    P v
    Sheet1.Cells.Clear
    LookedUpLater = Done()
End Function

Public Function LongTexts() As String
    On Error Resume Next
    Dim i As Integer
    Range("A1").Value = String(300, "a")
    Range("A2").Value = String(255, "b")
    Range("A3").Value = String(256, "c")
    Range("B1").Formula = "=MATCH(A1,A1:A3,0)"
    Range("B2").Formula = "=MATCH(A2,A1:A3,0)"
    Range("B3").Formula = "=MATCH(A3,A1:A3,0)"
    Range("B4").Formula = "=VLOOKUP(A1,A1:A3,1,FALSE)"
    Range("B5").Formula = "=VLOOKUP(A2,A1:A3,1,FALSE)"
    Range("B6").Formula = "=HLOOKUP(A1,A1:A3,1,FALSE)"
    Range("B7").Formula = "=LOOKUP(A1,A1:A3)"
    Range("B8").Formula = "=XMATCH(A1,A1:A3)"
    Range("B9").Formula = "=XLOOKUP(A1,A1:A3,A1:A3)"
    Range("B10").Formula = "=COUNTIF(A1:A3,A1)"
    Range("B11").Formula = "=COUNTIF(A1:A3,A2)"
    Range("B12").Formula = "=SUMIF(A1:A3,A3,A1:A3)"
    Range("B13").Formula = "=MATCH(A1,A1:A3,1)"
    Range("B14").Formula = "=SEARCH(A1,A1)"
    Range("B15").Formula = "=FIND(A1,A1)"
    Range("B16").Formula = "=A1=A1"
    Range("B17").Formula = "=EXACT(A1,A1)"
    Range("B18").Formula = "=SUBSTITUTE(A1,A1,""x"")"
    Range("B19").Formula = "=COUNTIFS(A1:A3,A1)"
    Range("B20").Formula = "=MATCH(""*""&A2,A1:A3,0)"
    For i = 1 To 20
        P Left(Range("B" & i).Text, 12)
    Next
    Sheet1.Cells.Clear
    LongTexts = Done()
End Function

Public Function RowsOfFormulas() As String
    Dim r As Variant
    On Error Resume Next
    Dim v As Variant
    Range("A1:C1").Value = Array(1, 2, 3)
    Range("A2:C2").Value = Array(4, 5, 6)
    v = Evaluate("A1:C1*2")
    P v
    P UBound(v, 1)
    v = Evaluate("A1:A2*2")
    P UBound(v, 1) & " " & UBound(v, 2)
    v = Evaluate("{1;2}")
    P UBound(v, 1) & " " & UBound(v, 2)
    v = Evaluate("TRANSPOSE(A1:A2)")
    P v
    v = Evaluate("A1*{5}")
    P TypeName(v)
    v = Evaluate("{5}")
    P TypeName(v)
    v = [A1:C1*2]
    P v
    v = Evaluate("IF(A1:C1>1,A1:C1,"""")")
    P v
    v = Evaluate("UNIQUE(A1:A2)")
    P TypeName(v)
    v = Evaluate("INDEX(A1:C2,2,0)")
    P TypeName(v)
    v = Evaluate("OFFSET(A1,1,1)")
    P TypeName(v)
    v = Evaluate("A1:B2 B1:C2")
    P TypeName(v)
    v = Evaluate("ROW(1:3)")
    P UBound(v, 1) & " " & UBound(v, 2)
    v = Evaluate("COLUMN(A:C)")
    P v
    r = Empty: r = Evaluate(String(255, "1")): P r
    r = Empty: r = Evaluate(String(256, "1")): P r
    r = Empty: r = Evaluate("""" & String(250, "x") & """") = String(250, "x"): P r
    Sheet1.Cells.Clear
    RowsOfFormulas = Done()
End Function

Public Function EmptyResults() As String
    Dim r As Variant
    On Error Resume Next
    Dim v As Variant
    Range("A1").Value = 1
    Range("A3").Value = 3
    r = Empty: r = TypeName(Application.IfNa(Empty, 1)): P r
    r = Empty: r = TypeName(Application.IfNa(Range("A2"), 1)): P r
    r = Empty: r = TypeName(Application.Ifs(True, Range("A2"))): P r
    r = Empty: r = TypeName(Application.Switch(1, 1, Range("A2"))): P r
    r = Empty: r = TypeName(Application.XLookup(1, Range("A1:A3"), Range("B1:B3"))): P r
    r = Empty: r = TypeName(Application.Index(Range("A1:A3"), 2)): P r
    v = Application.Unique(Range("A1:A3"))
    P TypeName(v)
    P v
    v = Application.Sort(Range("A1:A3"))
    P v
    v = Application.Filter(Range("A1:A3"), Range("A1:A3").Value)
    P TypeName(v)
    v = Application.Transpose(Range("A1:A3"))
    P v
    v = Application.Choose(Array(1, 2), Range("A1"), Range("A2"))
    P v
    r = Empty: r = TypeName(Evaluate("IF(TRUE,A2)")): P r
    r = Empty: r = TypeName(Evaluate("CHOOSE(1,A2)")): P r
    r = Empty: r = TypeName(Evaluate("IFERROR(A2,1)")): P r
    Sheet1.Cells.Clear
    EmptyResults = Done()
End Function

Public Function OtherSheets() As String
    Dim r As Variant
    On Error Resume Next
    Dim s As Object, w As Workbook, n As Integer
    Application.DisplayAlerts = False
    Set w = ThisWorkbook
    n = w.Sheets.Count
    Set s = w.Sheets.Add(Type:=xlExcel4MacroSheet)
    P TypeName(s) & " " & s.Type & " " & s.Index & " " & s.Name
    P s.CodeName
    P w.Worksheets.Count & " " & w.Sheets.Count & " " & w.Excel4MacroSheets.Count & " " & w.Excel4IntlMacroSheets.Count
    P s.UsedRange.Address
    P s.StandardWidth
    s.Range("A1").Value = 5
    s.Range("A2").Formula = "=SET.VALUE(B1,A1)"
    P Err.Number
    P s.Range("A2").Formula
    P s.Range("A2").FormulaLocal
    s.Range("A3").FormulaR1C1 = "=RETURN(R1C1)"
    P s.Range("A3").Formula
    P s.Range("A2").Text
    P w.Excel4MacroSheets(1).Name
    Set s = w.Sheets.Add(After:=w.Sheets(w.Sheets.Count), Count:=2, Type:=xlExcel4IntlMacroSheet)
    P s.Type & " " & s.Index & " " & s.Name
    P w.Excel4MacroSheets.Count & " " & w.Excel4IntlMacroSheets.Count
    r = Empty: r = w.Sheets.Add(Type:=99).Name: P r
    Err.Clear
    Do While w.Sheets.Count > n
        If w.Sheets(1).Type <> 3 And w.Sheets(1).Type <> 4 Then w.Sheets(w.Sheets.Count).Delete Else w.Sheets(1).Delete
        If Err.Number <> 0 Then Exit Do
    Loop
    P w.Sheets.Count = n
    OtherSheets = Done()
End Function

Public Function BooksOfKinds() As String
    On Error Resume Next
    Dim w As Workbook, before As Integer
    before = Workbooks.Count
    Set w = Workbooks.Add(xlWBATExcel4MacroSheet)
    P Err.Number
    P Letters(w.Name) & " " & w.Sheets.Count & " " & w.Sheets(1).Type & " " & w.Sheets(1).Name & " " & w.FileFormat
    w.Close False
    Set w = Workbooks.Add(xlWBATExcel4IntlMacroSheet)
    P Err.Number
    P Letters(w.Name) & " " & w.Sheets.Count & " " & w.Sheets(1).Type & " " & w.Sheets(1).Name
    w.Close False
    Set w = Workbooks.Add(xlWBATChart)
    P Err.Number
    P Letters(w.Name) & " " & w.Sheets.Count & " " & TypeName(w.Sheets(1)) & " " & w.Sheets(1).Name
    w.Close False
    Set w = Workbooks.Add(xlWBATWorksheet)
    P Letters(w.Name) & " " & w.Sheets.Count & " " & w.Sheets(1).Name
    w.Close False
    Set w = Nothing
    Set w = Workbooks.Add(77)
    P Err.Number
    P w Is Nothing
    Set w = Workbooks.Add("C:\no\such.xltx")
    P Err.Number
    P Workbooks.Count = before
    BooksOfKinds = Done()
End Function

Private Function Letters(ByVal name As String) As String
    Dim i As Integer
    For i = 1 To Len(name)
        If Mid(name, i, 1) Like "#" Then Letters = Letters & "#" Else Letters = Letters & Mid(name, i, 1)
    Next
End Function

Public Function EventsOfSheets() As String
    On Error Resume Next
    Dim s As Object
    Application.DisplayAlerts = False
    watching = True
    Set s = ThisWorkbook.Excel4MacroSheets.Add
    P Noted()
    s.Range("B2").Value = 1
    P Noted()
    s.Range("B3").Select
    P Noted()
    s.Delete
    P Noted()
    watching = False
    EventsOfSheets = Done()
End Function

Public Function EventsOfViews() As String
    Dim r As Variant
    On Error Resume Next
    Dim v As Object
    Sheet1.Activate
    Sheet1.Range("C3").Select
    Set v = ThisWorkbook.CustomViews.Add("seen")
    Sheet1.Range("A1").Select
    Worksheets(2).Activate
    Note "x"
    P Noted()
    watching = True
    v.Show
    P Noted()
    v.Show
    P Noted()
    Sheet1.Range("A1").Select
    P Noted()
    v.Show
    P Noted()
    watching = False
    v.Delete
    P Err.Number
    P v.Name
    r = Empty: r = TypeName(v.Parent): P r
    r = Empty: r = TypeName(ThisWorkbook.CustomViews.Parent): P r
    Sheet1.Range("A1").Select
    EventsOfViews = Done()
End Function

Public Function ViewsWithTables() As String
    Dim r As Variant
    On Error Resume Next
    Dim v As Object
    Set v = ThisWorkbook.CustomViews.Add("kept")
    Range("A1:B1").Value = Array("a", "b")
    Range("A2:B2").Value = Array(1, 2)
    Sheet1.ListObjects.Add xlSrcRange, Range("A1:B2"), , xlYes
    P Err.Number
    v.Show
    P Err.Number
    Err.Clear
    r = Empty: r = ThisWorkbook.CustomViews.Count: P r
    ThisWorkbook.CustomViews.Add "other": P 0
    ThisWorkbook.CustomViews("kept").Delete: P 0
    Sheet1.ListObjects(1).Delete
    r = Empty: r = ThisWorkbook.CustomViews.Count: P r
    ThisWorkbook.CustomViews("kept").Delete: P 0
    Sheet1.Cells.Clear
    ViewsWithTables = Done()
End Function

Public Function AutoMacrosLater() As String
    On Error Resume Next
    ThisWorkbook.RunAutoMacros xlAutoClose: P 0
    P Noted()
    ThisWorkbook.RunAutoMacros xlAutoClose: P 0
    P Noted()
    ThisWorkbook.RunAutoMacros xlAutoOpen: P 0
    P Noted()
    ThisWorkbook.RunAutoMacros xlAutoClose: P 0
    P Noted()
    ThisWorkbook.RunAutoMacros xlAutoActivate: P 0
    P Noted()
    ThisWorkbook.RunAutoMacros xlAutoDeactivate: P 0
    P Noted()
    ThisWorkbook.RunAutoMacros 9: P 0
    AutoMacrosLater = Done()
End Function

Sub Auto_Open()
    Note "auto open"
End Sub

Sub Auto_Close()
    Note "auto close"
End Sub

Sub Auto_Activate()
    Note "auto activate"
End Sub

Sub Auto_Deactivate()
    Note "auto deactivate"
End Sub

Public Function SmallParts() As String
    Dim r As Variant
    On Error Resume Next
    Dim b As Object, i As Integer, s As Long, t As String
    Set b = ThisWorkbook
    For i = 1 To 5
        P b.DocumentInspectors(i).Name
    Next
    r = Empty: r = b.DocumentInspectors(9).Name: P r
    r = Empty: r = TypeName(b.DocumentInspectors.Parent): P r
    r = Empty: r = b.RoutingSlip.Delivery: P r
    r = Empty: r = b.RoutingSlip.Status: P r
    r = Empty: r = b.RoutingSlip.TrackStatus: P r
    r = Empty: r = b.RoutingSlip.ReturnWhenDone: P r
    r = Empty: r = b.RoutingSlip.Subject: P r
    r = Empty: r = b.RoutingSlip.Message: P r
    r = Empty: r = b.SmartDocument.SolutionID: P r
    r = Empty: r = b.SmartDocument.SolutionURL: P r
    r = Empty: r = b.Sync.Status: P r
    r = Empty: r = b.Sync.ErrorType: P r
    r = Empty: r = b.Sync.LastSyncTime: P r
    r = Empty: r = b.Sync.WorkspaceLastChangedBy: P r
    r = Empty: r = b.Signatures.Subset: P r
    r = Empty: r = b.Signatures.CanAddSignatureLine: P r
    r = Empty: r = b.Signatures(1).IsSigned: P r
    r = Empty: r = b.XmlNamespaces.Value: P r
    r = Empty: r = b.XmlNamespaces(1).Uri: P r
    r = Empty: r = TypeName(b.Styles): P r
    r = Empty: r = b.HasMailer: P r
    r = Empty: r = b.PublishObjects.Parent.Name: P r
    r = Empty: r = b.WebOptions.Parent.Name: P r
    SmallParts = Done()
End Function

Public Function InspectedParts() As String
    On Error Resume Next
    Dim b As Object, i As Integer, s As Long, t As String
    Set b = ThisWorkbook
    For i = 1 To 5
        s = -1
        t = ""
        b.DocumentInspectors(i).Inspect s, t
        P i & " " & s & " " & (Len(t) > 0) & " " & Err.Number
        Err.Clear
    Next
    b.CustomXMLParts.Add "<a/>"
    Sheet1.Range("A1").AddComment "note"
    Sheet1.Rows(3).Hidden = True
    For i = 1 To 5
        s = -1
        t = ""
        b.DocumentInspectors(i).Inspect s, t
        P i & " " & s & " " & (Len(t) > 0)
        Err.Clear
    Next
    b.CustomXMLParts(b.CustomXMLParts.Count).Delete
    Sheet1.Range("A1").ClearComments
    Sheet1.Rows(3).Hidden = False
    InspectedParts = Done()
End Function

Public Function XmlOfProperties() As String
    Dim r As Variant
    On Error Resume Next
    Dim x As Object, n As Object
    ThisWorkbook.BuiltinDocumentProperties("Title").Value = "First"
    Set x = ThisWorkbook.CustomXMLParts(1)
    r = Empty: r = x.DocumentElement.ChildNodes.Count > 0: P r
    r = Empty: r = x.NamespaceManager.Count: P r
    r = Empty: r = x.NamespaceManager(1).Prefix: P r
    r = Empty: r = InStr(x.XML, "First") > 0: P r
    x.NamespaceManager.AddNamespace "dc", "http://purl.org/dc/elements/1.1/"
    Set n = x.SelectSingleNode("//dc:title")
    r = Empty: r = n Is Nothing: P r
    r = Empty: r = n.Text: P r
    r = Empty: r = n.XPath: P r
    n.Text = "Second": P 0
    r = Empty: r = ThisWorkbook.BuiltinDocumentProperties("Title").Value: P r
    Set x = ThisWorkbook.CustomXMLParts(2)
    r = Empty: r = x.DocumentElement.ChildNodes.Count > 0: P r
    r = Empty: r = InStr(x.XML, "<Application>") > 0: P r
    Set x = ThisWorkbook.CustomXMLParts(3)
    r = Empty: r = x.XML: P r
    r = Empty: r = x.DocumentElement.ChildNodes.Count: P r
    ThisWorkbook.BuiltinDocumentProperties("Title").Value = ""
    XmlOfProperties = Done()
End Function

Public Function XmlLater() As String
    Dim r As Variant
    On Error Resume Next
    Dim x As Object, n As Object, i As Integer
    Set x = ThisWorkbook.CustomXMLParts.Add("<own xmlns=""urn:own"" xmlns:b=""urn:b"" one=""1""><!--c--><b:two b:at=""2"">x<![CDATA[<y>]]>z</b:two><?do it?><three/></own>")
    r = Empty: r = x.NamespaceManager.Count: P r
    x.NamespaceManager.AddNamespace "o", "urn:own"
    For i = 1 To x.NamespaceManager.Count
        P x.NamespaceManager(i).Prefix & "=" & x.NamespaceManager(i).NamespaceURI
    Next
    r = Empty: r = x.NamespaceManager("o").NamespaceURI: P r
    r = Empty: r = x.NamespaceManager.LookupNamespace("none"): P r
    x.NamespaceManager.AddNamespace "o", "urn:other": P 0
    r = Empty: r = x.NamespaceManager.LookupNamespace("o"): P r
    r = Empty: r = x.NamespaceManager.Count: P r
    r = Empty: r = x.NamespaceManager(9).Prefix: P r
    x.NamespaceManager.AddNamespace "o", "urn:own": P 0
    r = Empty: r = x.DocumentElement.ChildNodes.Count: P r
    For i = 1 To x.DocumentElement.ChildNodes.Count
        Set n = x.DocumentElement.ChildNodes(i)
        P n.NodeType & " " & n.BaseName & " " & n.XPath & " " & n.NamespaceURI
        P n.NodeValue
        P n.Text
    Next
    Set n = x.DocumentElement.ChildNodes(2)
    r = Empty: r = n.ChildNodes.Count: P r
    For i = 1 To n.ChildNodes.Count
        P n.ChildNodes(i).NodeType & " " & n.ChildNodes(i).XPath & " " & n.ChildNodes(i).NodeValue & " " & n.ChildNodes(i).XML
    Next
    r = Empty: r = n.Attributes(1).XPath: P r
    r = Empty: r = n.Attributes(1).NamespaceURI: P r
    r = Empty: r = n.Attributes(1).XML: P r
    r = Empty: r = n.Attributes(1).ParentNode Is Nothing: P r
    r = Empty: r = n.Attributes(1).NextSibling Is Nothing: P r
    r = Empty: r = x.DocumentElement.Attributes.Count: P r
    r = Empty: r = x.DocumentElement.Attributes(1).XPath: P r
    r = Empty: r = x.DocumentElement.ParentNode Is Nothing: P r
    r = Empty: r = x.DocumentElement.ParentNode.NodeType: P r
    r = Empty: r = x.DocumentElement.ParentNode.XPath: P r
    r = Empty: r = TypeName(n.OwnerPart): P r
    r = Empty: r = TypeName(n.OwnerDocument): P r
    r = Empty: r = TypeName(n.Parent): P r
    r = Empty: r = x.DocumentElement.ChildNodes(9).XML: P r
    r = Empty: r = x.DocumentElement.ChildNodes(0).XML: P r
    n.NodeValue = "whole": P 0
    r = Empty: r = n.XML: P r
    n.FirstChild.NodeValue = "part": P 0
    r = Empty: r = n.XML: P r
    n.AppendChildSubtree "<b:q xmlns:b=""urn:b"">1</b:q>": P 0
    r = Empty: r = n.XML: P r
    n.AppendChildSubtree "<open>": P 0
    n.InsertNodeBefore "p", "urn:b", 1, "2", n.LastChild: P 0
    r = Empty: r = n.XML: P r
    n.ReplaceChildSubtree "<r/>", n.FirstChild: P 0
    r = Empty: r = n.XML: P r
    n.AppendChildNode "", "", 3, "text": P 0
    r = Empty: r = n.XML: P r
    n.AppendChildNode "", "", 8, "said": P 0
    r = Empty: r = n.XML: P r
    n.AppendChildNode "at", "urn:b", 2, "3": P 0
    r = Empty: r = n.XML: P r
    x.AddNode x.DocumentElement, "late", "urn:none": P 0
    r = Empty: r = x.DocumentElement.LastChild.XML: P r
    r = Empty: r = x.DocumentElement.SelectNodes("o:late").Count: P r
    r = Empty: r = x.DocumentElement.SelectNodes("b:two").Count: P r
    r = Empty: r = x.SelectNodes("count(//*)").Count: P r
    r = Empty: r = x.SelectSingleNode("/").XPath: P r
    r = Empty: r = x.SchemaCollection.Count: P r
    r = Empty: r = x.Errors.Count: P r
    x.Errors.Add n, "Wrong", "It is wrong": P 0
    r = Empty: r = x.Errors.Count: P r
    r = Empty: r = x.Errors(1).Name & x.Errors(1).Text & x.Errors(1).Type & x.Errors(1).ErrorCode: P r
    r = Empty: r = x.Errors(1).Node.BaseName: P r
    x.Errors(1).Delete: P 0
    r = Empty: r = x.Errors.Count: P r
    x.DocumentElement.Delete: P 0
    r = Empty: r = x.XML: P r
    x.Delete: P 0
    r = Empty: r = n.XML: P r
    r = Empty: r = n.XPath: P r
    XmlLater = Done()
End Function

Public Function XmlOfLoaded() As String
    Dim r As Variant
    On Error Resume Next
    Dim x As Object, i As Integer
    Set x = ThisWorkbook.CustomXMLParts.Add
    r = Empty: r = x.NamespaceURI: P r
    r = Empty: r = x.DocumentElement Is Nothing: P r
    r = Empty: r = x.LoadXML("<a>"): P r
    r = Empty: r = x.LoadXML("<a/>"): P r
    r = Empty: r = x.XML: P r
    r = Empty: r = x.DocumentElement.XPath: P r
    r = Empty: r = x.NamespaceManager.Count: P r
    r = Empty: r = x.NamespaceManager(1).Prefix & "=" & x.NamespaceManager(1).NamespaceURI: P r
    r = Empty: r = x.LoadXML("<b/>"): P r
    r = Empty: r = x.Load("C:\no\such.xml"): P r
    ThisWorkbook.CustomXMLParts.Add "<open>": P 0
    ThisWorkbook.CustomXMLParts.Add "text": P 0
    ThisWorkbook.CustomXMLParts.Add "<?xml version=""1.0"" encoding=""utf-16""?><c d=""&quot;&amp;"">&lt;</c>": P 0
    Set x = ThisWorkbook.CustomXMLParts(ThisWorkbook.CustomXMLParts.Count)
    r = Empty: r = x.XML: P r
    r = Empty: r = x.DocumentElement.Text: P r
    r = Empty: r = x.DocumentElement.Attributes(1).NodeValue: P r
    r = Empty: r = x.DocumentElement.Attributes(1).XML: P r
    For i = ThisWorkbook.CustomXMLParts.Count To 1 Step -1
        If Not ThisWorkbook.CustomXMLParts(i).BuiltIn Then ThisWorkbook.CustomXMLParts(i).Delete
    Next
    r = Empty: r = ThisWorkbook.CustomXMLParts.Count: P r
    r = Empty: r = ThisWorkbook.CustomXMLParts("urn:none").Id: P r
    XmlOfLoaded = Done()
End Function

Public Function EditedLater() As String
    Dim r As Variant
    On Error Resume Next
    Dim e As Object
    Sheet1.Range("A1:B3").Value = 3
    Set e = Sheet1.Protection.AllowEditRanges.Add("Free", Sheet1.Range("A1:B3"))
    Sheet1.Protect AllowSorting:=True
    Sheet1.Range("A1:B3").Sort Sheet1.Range("A1"), xlDescending: P 0
    Sheet1.Range("A1:C3").Value = 1: P 0
    Sheet1.Range("A1:B3").ClearContents: P 0
    Sheet1.Range("A1").Interior.Color = 255: P 0
    Sheet1.Range("A1:A2").Merge: P 0
    Sheet1.Range("A1").AddComment "x": P 0
    Sheet1.Range("A3").EntireRow.Delete: P 0
    e.Title = "Other": P 0
    r = Empty: r = e.Title: P r
    Set e.Range = Sheet1.Range("C1"): P 0
    e.ChangePassword "x": P 0
    r = Empty: r = Sheet1.Protection.AllowEditRanges("free").Title: P r
    Sheet1.Unprotect
    e.ChangePassword "x": P 0
    Sheet1.Protect
    e.Unprotect "x": P 0
    r = Empty: r = Sheet1.Range("A1").AllowEdit: P r
    Sheet1.Unprotect
    Sheet1.Protect
    r = Empty: r = Sheet1.Range("A1").AllowEdit: P r
    r = Empty: r = Sheet1.Range("A1:C1").AllowEdit: P r
    Sheet1.Unprotect
    Sheet1.Rows(1).Insert
    r = Empty: r = e.Range.Address: P r
    Sheet1.Range("A2:B4").Cut Sheet1.Range("D2")
    r = Empty: r = e.Range.Address: P r
    Sheet1.Columns("D:E").Delete
    r = Empty: r = Sheet1.Protection.AllowEditRanges.Count: P r
    r = Empty: r = e.Range.Address: P r
    e.Delete: P 0
    Sheet1.Cells.Clear
    EditedLater = Done()
End Function
