' The parts of a workbook of XML in depth, with their events; macros that run by their names in another workbook; dialog sheets.
'== Listener class
Option Explicit
Public WithEvents parts As CustomXMLParts
Public WithEvents part As CustomXMLPart

Private Sub parts_PartAfterAdd(ByVal NewPart As CustomXMLPart)
    Note "added " & NewPart.XML
End Sub

Private Sub parts_PartAfterLoad(ByVal Part As CustomXMLPart)
    Note "loaded " & Part.XML
End Sub

Private Sub parts_PartBeforeDelete(ByVal OldPart As CustomXMLPart)
    Note "deleting " & OldPart.XML
End Sub

Private Sub part_NodeAfterInsert(ByVal NewNode As CustomXMLNode, ByVal InUndoRedo As Boolean)
    Note "inserted " & NewNode.XPath & " " & NewNode.XML & " " & CInt(InUndoRedo)
End Sub

Private Sub part_NodeAfterDelete(ByVal OldNode As CustomXMLNode, ByVal OldParentNode As CustomXMLNode, ByVal OldNextSibling As CustomXMLNode, ByVal InUndoRedo As Boolean)
    Note "deleted " & OldNode.XML & " of " & OldParentNode.XPath & " before " & (OldNextSibling Is Nothing) & " " & CInt(InUndoRedo)
End Sub

Private Sub part_NodeAfterReplace(ByVal OldNode As CustomXMLNode, ByVal NewNode As CustomXMLNode, ByVal InUndoRedo As Boolean)
    Note "replaced " & OldNode.XML & " by " & NewNode.XPath & " " & NewNode.XML & " " & CInt(InUndoRedo)
End Sub

'== Module1
Option Explicit
Public notes As String

Public Sub Note(ByVal text As String)
    notes = notes & text & ";"
End Sub

Private Function Noted() As String
    Noted = notes
    If Len(notes) = 0 Then Noted = "nothing"
    notes = ""
End Function

Public Function WhiteSpace() As String
    Dim r As Variant
    On Error Resume Next
    Dim x As CustomXMLPart, i As Integer
    Set x = ThisWorkbook.CustomXMLParts.Add("<a> <b/> x <c> </c>" & vbLf & "</a>")
    r = Empty: r = x.XML: P r
    r = Empty: r = x.DocumentElement.ChildNodes.Count: P r
    For i = 1 To x.DocumentElement.ChildNodes.Count
        P x.DocumentElement.ChildNodes(i).NodeType & "[" & x.DocumentElement.ChildNodes(i).Text & "]" & x.DocumentElement.ChildNodes(i).BaseName & " " & x.DocumentElement.ChildNodes(i).XPath
    Next
    r = Empty: r = x.DocumentElement.Text: P r
    x.DocumentElement.AppendChildNode "d": P 0
    r = Empty: r = x.XML: P r
    r = Empty: r = x.DocumentElement.XML: P r
    x.Delete
    Set x = ThisWorkbook.CustomXMLParts.Add("<?xml version=""1.0""?>" & vbLf & "<!--before--><a t='1'></a><!--after-->")
    r = Empty: r = x.XML: P r
    r = Empty: r = x.DocumentElement.XML: P r
    r = Empty: r = x.DocumentElement.ParentNode.ChildNodes.Count: P r
    r = Empty: r = x.DocumentElement.ParentNode.BaseName: P r
    r = Empty: r = x.DocumentElement.ParentNode.NodeValue: P r
    r = Empty: r = x.DocumentElement.ParentNode.Text: P r
    r = Empty: r = x.DocumentElement.ParentNode.XML: P r
    x.DocumentElement.AppendChildNode "", "", msoCustomXMLNodeText, "x": P 0
    r = Empty: r = x.XML: P r
    r = Empty: r = x.DocumentElement.FirstChild.BaseName: P r
    r = Empty: r = x.DocumentElement.FirstChild.HasChildNodes: P r
    r = Empty: r = x.DocumentElement.FirstChild.Attributes.Count: P r
    r = Empty: r = x.DocumentElement.FirstChild.ChildNodes.Count: P r
    r = Empty: r = x.DocumentElement.FirstChild.FirstChild Is Nothing: P r
    x.Delete
    WhiteSpace = Done()
End Function

Public Function NamesOfBuiltIn() As String
    Dim r As Variant
    On Error Resume Next
    Dim x As CustomXMLPart, i As Integer, j As Integer
    For j = 1 To 3
        Set x = ThisWorkbook.CustomXMLParts(j)
        For i = 1 To x.DocumentElement.ChildNodes.Count
            P x.DocumentElement.ChildNodes(i).XPath
        Next
        P x.DocumentElement.Attributes.Count
        P Left(x.XML, 5)
    Next
    r = Empty: r = ThisWorkbook.CustomXMLParts(1).NamespaceManager.LookupNamespace("ns0"): P r
    r = Empty: r = ThisWorkbook.CustomXMLParts(2).NamespaceManager.LookupNamespace("ns0"): P r
    r = Empty: r = ThisWorkbook.CustomXMLParts(2).NamespaceManager.Count: P r
    r = Empty: r = ThisWorkbook.CustomXMLParts(3).NamespaceManager.Count: P r
    Set x = ThisWorkbook.CustomXMLParts(3)
    x.DocumentElement.ChildNodes(2).Text = "short": P 0
    r = Empty: r = x.XML: P r
    r = Empty: r = ThisWorkbook.CustomXMLParts.Count: P r
    ThisWorkbook.CustomXMLParts(1).DocumentElement.ChildNodes(1).Delete: P 0
    ThisWorkbook.CustomXMLParts(1).DocumentElement.AppendChildNode "more": P 0
    x.DocumentElement.ChildNodes(2).Text = "": P 0
    ThisWorkbook.CustomXMLParts(3).LoadXML "<a/>": P 0
    x.DocumentElement.ChildNodes(1).Text = "not a day": P 0
    r = Empty: r = x.DocumentElement.ChildNodes(1).Text: P r
    x.DocumentElement.ChildNodes(1).Text = "2020-01-02T00:00:00": P 0
    r = Empty: r = x.DocumentElement.ChildNodes(1).Text: P r
    x.DocumentElement.ChildNodes(1).Text = "": P 0
    NamesOfBuiltIn = Done()
End Function

Public Function SchemasOfParts() As String
    Dim r As Variant
    On Error Resume Next
    Dim x As CustomXMLPart, s As Object, i As Integer
    Set x = ThisWorkbook.CustomXMLParts.Add("<own xmlns=""urn:own"" xmlns:b=""urn:b""><b:two/><c xmlns=""urn:c""/></own>")
    r = Empty: r = x.SchemaCollection.Count: P r
    For i = 1 To x.SchemaCollection.Count
        P TypeName(x.SchemaCollection(i)) & " " & x.SchemaCollection(i).NamespaceURI & " " & x.SchemaCollection(i).Location
        P x.SchemaCollection.NamespaceURI(i)
    Next
    r = Empty: r = x.SchemaCollection("urn:own").NamespaceURI: P r
    r = Empty: r = x.SchemaCollection(9).NamespaceURI: P r
    r = Empty: r = x.SchemaCollection.Validate: P r
    r = Empty: r = x.NamespaceManager.Count: P r
    For i = 1 To x.NamespaceManager.Count
        P x.NamespaceManager(i).Prefix & "=" & x.NamespaceManager(i).NamespaceURI
    Next
    r = Empty: r = TypeName(x.SchemaCollection.Add("urn:more")): P r
    r = Empty: r = x.SchemaCollection.Count: P r
    r = Empty: r = x.SchemaCollection(x.SchemaCollection.Count).NamespaceURI: P r
    x.SchemaCollection(1).Delete: P 0
    r = Empty: r = x.SchemaCollection.Count: P r
    x.SchemaCollection(1).Reload: P 0
    x.SchemaCollection = x.SchemaCollection
    P Err.Number
    x.Delete
    Set x = ThisWorkbook.CustomXMLParts.Add("<a/>")
    r = Empty: r = x.SchemaCollection.Count: P r
    r = Empty: r = x.SchemaCollection.Validate: P r
    x.Delete
    SchemasOfParts = Done()
End Function

Public Function ErrorsOfParts() As String
    Dim r As Variant
    On Error Resume Next
    Dim x As CustomXMLPart, e As CustomXMLValidationError
    Set x = ThisWorkbook.CustomXMLParts.Add("<a><b/></a>")
    x.Errors.Add x.DocumentElement.FirstChild, "Wrong", "It is wrong": P 0
    r = Empty: r = x.Errors.Count: P r
    Set e = x.Errors(1)
    P Err.Number
    r = Empty: r = e.Name: P r
    r = Empty: r = e.Text: P r
    r = Empty: r = e.Type: P r
    r = Empty: r = e.ErrorCode: P r
    r = Empty: r = e.Node.BaseName: P r
    x.Errors.Add x.DocumentElement, "Other", "It is too", False: P 0
    r = Empty: r = x.Errors.Count: P r
    x.DocumentElement.AppendChildNode "c": P 0
    r = Empty: r = x.Errors.Count: P r
    x.Errors(1).Delete: P 0
    r = Empty: r = x.Errors.Count: P r
    r = Empty: r = x.Errors(9).Name: P r
    x.Delete
    ErrorsOfParts = Done()
End Function

Public Function ParentsAndSameness() As String
    Dim r As Variant
    On Error Resume Next
    Dim x As CustomXMLPart
    Set x = ThisWorkbook.CustomXMLParts.Add("<own xmlns=""urn:own"" at=""1""><one/><two>x</two></own>")
    r = Empty: r = TypeName(x.Parent): P r
    r = Empty: r = TypeName(x.DocumentElement.Parent): P r
    r = Empty: r = TypeName(x.DocumentElement.FirstChild.Parent): P r
    r = Empty: r = TypeName(x.DocumentElement.ChildNodes.Parent): P r
    r = Empty: r = TypeName(x.SelectNodes("*").Parent): P r
    r = Empty: r = TypeName(x.SelectSingleNode("*").Parent): P r
    r = Empty: r = TypeName(x.NamespaceManager.Parent): P r
    r = Empty: r = TypeName(x.NamespaceManager(1).Parent): P r
    r = Empty: r = TypeName(x.SchemaCollection.Parent): P r
    r = Empty: r = TypeName(x.Errors.Parent): P r
    r = Empty: r = TypeName(ThisWorkbook.CustomXMLParts.Parent): P r
    r = Empty: r = TypeName(x.Application): P r
    r = Empty: r = x.Creator: P r
    r = Empty: r = x.DocumentElement Is x.DocumentElement: P r
    r = Empty: r = x.DocumentElement.FirstChild Is x.DocumentElement.ChildNodes(1): P r
    r = Empty: r = ThisWorkbook.CustomXMLParts(4) Is x: P r
    r = Empty: r = ThisWorkbook.CustomXMLParts Is ThisWorkbook.CustomXMLParts: P r
    x.Delete
    ParentsAndSameness = Done()
End Function

Public Function NewNodes() As String
    Dim r As Variant
    On Error Resume Next
    Dim x As CustomXMLPart
    Set x = ThisWorkbook.CustomXMLParts.Add("<own xmlns=""urn:own"" at=""1""><one/><two>x</two></own>")
    x.DocumentElement.AppendChildNode "new", "urn:new": P 0
    r = Empty: r = x.DocumentElement.LastChild.XPath: P r
    r = Empty: r = x.NamespaceManager.Count: P r
    r = Empty: r = x.NamespaceManager(3).Prefix: P r
    x.DocumentElement.Attributes(1).NodeValue = "2": P 0
    r = Empty: r = x.DocumentElement.Attributes(1).Text: P r
    x.DocumentElement.Attributes(1).Text = "3": P 0
    r = Empty: r = x.DocumentElement.Attributes(1).NodeValue: P r
    x.DocumentElement.Attributes(1).Delete: P 0
    r = Empty: r = x.DocumentElement.Attributes.Count: P r
    x.DocumentElement.AppendChildNode "bad name": P 0
    x.DocumentElement.AppendChildNode "": P 0
    x.DocumentElement.AppendChildNode "pi", "", msoCustomXMLNodeProcessingInstruction, "go": P 0
    x.DocumentElement.AppendChildNode "", "", msoCustomXMLNodeCData, "<z>": P 0
    r = Empty: r = x.DocumentElement.LastChild.NodeType: P r
    r = Empty: r = x.DocumentElement.XML: P r
    x.DocumentElement.AppendChildNode "p:q", "urn:p": P 0
    r = Empty: r = x.DocumentElement.LastChild.XML: P r
    x.DocumentElement.AppendChildNode "", "", msoCustomXMLNodeText, "a & b" & vbLf & "c": P 0
    r = Empty: r = x.DocumentElement.LastChild.XML: P r
    r = Empty: r = x.DocumentElement.LastChild.XPath: P r
    x.DocumentElement.Text = "all": P 0
    r = Empty: r = x.XML: P r
    x.Delete
    NewNodes = Done()
End Function

Public Function NodeOfKindDocument() As String
    On Error Resume Next
    Dim x As CustomXMLPart
    Set x = ThisWorkbook.CustomXMLParts.Add("<a/>")
    x.DocumentElement.AppendChildNode "x", "", msoCustomXMLNodeDocument: P 0
    x.Delete
    NodeOfKindDocument = Done()
End Function

Public Function NodesOfText() As String
    Dim r As Variant
    On Error Resume Next
    Dim x As CustomXMLPart
    Set x = ThisWorkbook.CustomXMLParts.Add("<a>x</a>")
    x.DocumentElement.FirstChild.AppendChildNode "q": P 0
    r = Empty: r = x.XML: P r
    x.Delete
    NodesOfText = Done()
End Function

Public Function NodesDeleted() As String
    Dim r As Variant
    On Error Resume Next
    Dim x As CustomXMLPart, n As CustomXMLNode
    Set x = ThisWorkbook.CustomXMLParts.Add("<own xmlns=""urn:own"" at=""1""><one/><two>x</two></own>")
    Set n = x.DocumentElement.FirstChild
    n.Delete
    P Err.Number
    r = Empty: r = n.XML: P r
    r = Empty: r = n.BaseName: P r
    r = Empty: r = n.XPath: P r
    x.Delete
    NodesDeleted = Done()
End Function

Public Function NodesDeletedLater() As String
    Dim r As Variant
    On Error Resume Next
    Dim x As CustomXMLPart, n As CustomXMLNode
    Set x = ThisWorkbook.CustomXMLParts.Add("<own xmlns=""urn:own"" at=""1""><one/><two>x</two></own>")
    Set n = x.DocumentElement.FirstChild
    n.Delete
    r = Empty: r = n.ParentNode Is Nothing: P r
    r = Empty: r = n.OwnerPart Is Nothing: P r
    n.Delete: P 0
    x.Delete
    NodesDeletedLater = Done()
End Function

Public Function NodesRemoved() As String
    Dim r As Variant
    On Error Resume Next
    Dim x As CustomXMLPart, n As CustomXMLNode
    Set x = ThisWorkbook.CustomXMLParts.Add("<own xmlns=""urn:own"" at=""1""><one/><two>x</two></own>")
    x.DocumentElement.RemoveChild x.DocumentElement: P 0
    r = Empty: r = x.XML: P r
    x.Delete
    NodesRemoved = Done()
End Function

Public Function PartsDeleted() As String
    Dim r As Variant
    On Error Resume Next
    Dim x As CustomXMLPart
    Set x = ThisWorkbook.CustomXMLParts.Add("<own xmlns=""urn:own"" at=""1""><one/><two>x</two></own>")
    x.Delete
    r = Empty: r = x.DocumentElement.XML: P r
    r = Empty: r = x.Id = "": P r
    r = Empty: r = x.BuiltIn: P r
    r = Empty: r = x.NamespaceURI: P r
    PartsDeleted = Done()
End Function

Public Function PartsDeletedTwice() As String
    On Error Resume Next
    Dim x As CustomXMLPart
    Set x = ThisWorkbook.CustomXMLParts.Add("<a/>")
    x.Delete
    x.Delete: P 0
    PartsDeletedTwice = Done()
End Function

Public Function EventsOfParts() As String
    On Error Resume Next
    Dim l As New Listener, x As CustomXMLPart, n As CustomXMLNode
    Set l.parts = ThisWorkbook.CustomXMLParts
    Set x = ThisWorkbook.CustomXMLParts.Add("<a><b/><c>x</c></a>")
    P Noted()
    Set l.part = x
    x.DocumentElement.AppendChildNode "d", "", msoCustomXMLNodeElement, "y"
    P Noted()
    x.DocumentElement.AppendChildNode "at", "", msoCustomXMLNodeAttribute, "1"
    P Noted()
    x.DocumentElement.AppendChildSubtree "<e><f/></e>"
    P Noted()
    x.DocumentElement.FirstChild.Delete
    P Noted()
    x.DocumentElement.FirstChild.Text = "new"
    P Noted()
    x.DocumentElement.FirstChild.FirstChild.NodeValue = "newer"
    P Noted()
    x.DocumentElement.Attributes(1).NodeValue = "2"
    P Noted()
    x.DocumentElement.ReplaceChildNode x.DocumentElement.FirstChild, "g"
    P Noted()
    x.DocumentElement.ReplaceChildSubtree "<h/>", x.DocumentElement.FirstChild
    P Noted()
    x.DocumentElement.FirstChild.Text = "in"
    P Noted()
    x.DocumentElement.FirstChild.Text = "in"
    P Noted()
    x.DocumentElement.FirstChild.Text = ""
    P Noted()
    Application.EnableEvents = False
    x.DocumentElement.AppendChildNode "quiet"
    P Noted()
    Application.EnableEvents = True
    x.Delete
    P Noted()
    Set x = ThisWorkbook.CustomXMLParts.Add
    P Noted()
    Set l.part = x
    x.LoadXML "<z/>"
    P Noted()
    x.Delete
    P Noted()
    EventsOfParts = Done()
End Function

Public Function OtherBooksMacros() As String
    On Error Resume Next
    Dim w As Workbook, path As String
    path = Environ$("TEMP") & "\freeslate-u.xlsm"

    Kill path
    Err.Clear
    ThisWorkbook.SaveCopyAs path
    P Err.Number
    Set w = Workbooks.Open(path)
    P Err.Number
    P Application.Run("'freeslate-u.xlsm'!OwnNotes")
    w.RunAutoMacros xlAutoOpen: P 0
    P Application.Run("'freeslate-u.xlsm'!OwnNotes")
    w.RunAutoMacros xlAutoOpen: P 0
    P Application.Run("'freeslate-u.xlsm'!OwnNotes")
    w.RunAutoMacros xlAutoClose: P 0
    P Application.Run("'freeslate-u.xlsm'!OwnNotes")
    w.RunAutoMacros xlAutoClose: P 0
    P Application.Run("'freeslate-u.xlsm'!OwnNotes")
    w.RunAutoMacros xlAutoActivate: P 0
    P Application.Run("'freeslate-u.xlsm'!OwnNotes")
    w.Close False
    Set w = Workbooks.Open(path)
    w.RunAutoMacros xlAutoActivate: P 0
    P Application.Run("'freeslate-u.xlsm'!OwnNotes")
    w.RunAutoMacros xlAutoClose: P 0
    P Application.Run("'freeslate-u.xlsm'!OwnNotes")
    ThisWorkbook.Activate
    w.RunAutoMacros xlAutoClose: P 0
    P Application.Run("'freeslate-u.xlsm'!OwnNotes")
    w.Close False
    Kill path
    OtherBooksMacros = Done()
End Function

Public Function OwnNotes(Optional ByVal nothing_ As Variant) As String
    OwnNotes = notes
    notes = ""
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

Public Function DialogSheets() As String
    Dim r As Variant
    On Error Resume Next
    Dim s As Object, f As Object, n As Integer
    Application.DisplayAlerts = False
    n = ThisWorkbook.Sheets.Count
    Set s = ThisWorkbook.Sheets.Add(Type:=xlDialogSheet)
    P Err.Number
    r = Empty: r = TypeName(s): P r
    r = Empty: r = s.Name: P r
    r = Empty: r = s.Index: P r
    r = Empty: r = s.Visible: P r
    r = Empty: r = s.CodeName: P r
    r = Empty: r = ThisWorkbook.DialogSheets.Count: P r
    r = Empty: r = ThisWorkbook.Worksheets.Count: P r
    r = Empty: r = TypeName(ThisWorkbook.DialogSheets(1)): P r
    r = Empty: r = s.DrawingObjects.Count: P r
    r = Empty: r = s.Shapes.Count: P r
    r = Empty: r = s.Shapes(1).Name: P r
    r = Empty: r = s.Shapes(1).Type: P r
    r = Empty: r = s.Buttons(1).Caption: P r
    r = Empty: r = s.Buttons(1).DefaultButton: P r
    r = Empty: r = s.Buttons(2).CancelButton: P r
    r = Empty: r = s.Buttons(1).DismissButton: P r
    r = Empty: r = s.Buttons(1).HelpButton: P r
    r = Empty: r = s.EditBoxes.Count: P r
    r = Empty: r = s.Labels.Count: P r
    r = Empty: r = s.DefaultButton: P r
    r = Empty: r = s.Focus: P r
    Set f = s.DialogFrame
    r = Empty: r = f.Name: P r
    r = Empty: r = f.Caption: P r
    r = Empty: r = f.Text: P r
    r = Empty: r = f.Left & " " & f.Top & " " & f.Width & " " & f.Height: P r
    r = Empty: r = f.Locked: P r
    r = Empty: r = f.LockedText: P r
    r = Empty: r = f.OnAction: P r
    f.Caption = "Own": P 0
    r = Empty: r = f.Caption: P r
    f.Width = 200: P 0
    r = Empty: r = f.Width: P r
    r = Empty: r = f.Characters.Text: P r
    r = Empty: r = TypeName(f.Parent): P r
    r = Empty: r = s.ProtectContents: P r
    r = Empty: r = s.EnableSelection: P r
    r = Empty: r = s.ScrollArea: P r
    r = Empty: r = s.Tab.Color: P r
    r = Empty: r = s.Range("A1").Value: P r
    r = Empty: r = s.Cells(1, 1).Value: P r
    r = Empty: r = s.UsedRange.Address: P r
    r = Empty: r = s.PageSetup.Orientation: P r
    r = Empty: r = s.Hide: P r
    s.Name = "Ask": P 0
    r = Empty: r = ThisWorkbook.DialogSheets("Ask").Name: P r
    s.Copy After:=s: P 0
    r = Empty: r = ThisWorkbook.DialogSheets.Count: P r
    r = Empty: r = ActiveSheet.Name: P r
    Do While ThisWorkbook.Sheets.Count > n
        ThisWorkbook.DialogSheets(1).Delete
        If Err.Number <> 0 Then Exit Do
    Loop
    P Err.Number
    P ThisWorkbook.Sheets.Count = n
    DialogSheets = Done()
End Function
