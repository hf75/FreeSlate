' Each in a workbook of its own
' What classes hear of custom XML parts, their schemas and the errors found in them. No schema is installed: that would change what the user has.
Option Explicit
Public Heard As String

Private Sub E()
    If Err.Number <> 0 Then P "E" & Err.Number
    Err.Clear
End Sub

Private Sub Note(what As String)
    P what & ": " & Heard
    Heard = ""
End Sub

Function PartEvents() As String
    Dim l As New Listener, x As CustomXMLParts, c As CustomXMLPart, d As CustomXMLPart
    On Error Resume Next
    Set x = ThisWorkbook.CustomXMLParts
    Set l.Parts = x
    Set c = x.Add("<a/>")
    Note "added"
    Set d = x.Add
    Note "added empty"
    d.LoadXML "<b/>"
    Note "loaded"
    c.DocumentElement.Text = "1"
    Note "text"
    c.Delete
    Note "deleted"
    Set l.Parts = Nothing
    x.Add "<c/>"
    Note "nobody"
    PartEvents = Done
End Function

Function OtherCollection() As String
    Dim l As New Listener, c As CustomXMLPart
    On Error Resume Next
    Set l.Parts = ThisWorkbook.CustomXMLParts
    Set c = ThisWorkbook.CustomXMLParts.Add("<a xmlns='urn:a'/>")
    Note "another object"
    Set l.Parts = ThisWorkbook.CustomXMLParts.SelectByNamespace("urn:a")
    ThisWorkbook.CustomXMLParts.Add "<b xmlns='urn:a'/>"
    Note "some of them"
    ThisWorkbook.CustomXMLParts.Add "<b/>"
    Note "none of them"
    OtherCollection = Done
End Function

Function NodeEvents() As String
    Dim l As New Listener, c As CustomXMLPart, r As CustomXMLNode
    On Error Resume Next
    Set c = ThisWorkbook.CustomXMLParts.Add("<r a='1'><m/><n>t</n></r>")
    Set l.Part = c
    Set r = c.DocumentElement
    r.AppendChildNode "x"
    Note "append"
    r.AppendChildNode "y", "", msoCustomXMLNodeElement, "v"
    Note "append with text"
    r.AppendChildNode "z", "", msoCustomXMLNodeAttribute, "v"
    Note "attribute"
    r.AppendChildSubtree "<s><t/></s>"
    Note "subtree"
    r.InsertNodeBefore "b", "", msoCustomXMLNodeElement, "", r.FirstChild
    Note "before"
    r.ChildNodes(3).Text = "u"
    Note "text"
    r.ChildNodes(2).Text = "w"
    Note "text of an empty one"
    r.Attributes(1).Text = "2"
    Note "text of an attribute"
    r.ChildNodes(3).FirstChild.NodeValue = "q"
    Note "value"
    r.ReplaceChildNode r.ChildNodes(1), "rep"
    Note "replaced"
    r.ReplaceChildSubtree "<rs/>", r.ChildNodes(1)
    Note "replaced by a subtree"
    r.ChildNodes(1).Delete
    Note "deleted"
    r.RemoveChild r.LastChild
    Note "removed"
    r.Attributes(1).Delete
    Note "attribute deleted"
    c.Delete
    Note "part"
    NodeEvents = Done
End Function

Function Errors() As String
    Dim c As CustomXMLPart, v As CustomXMLValidationErrors, n As CustomXMLNode
    On Error Resume Next
    Set c = ThisWorkbook.CustomXMLParts.Add("<r a='1'><m/><n>t</n></r>")
    Set v = c.Errors
    P v Is Nothing
    P v.Count
    v.Add c.DocumentElement.FirstChild, "First", "What is wrong"
    E
    v.Add c.DocumentElement.LastChild, "Second", "What is wrong too", False
    E
    v.Add c.DocumentElement, "Third"
    E
    P v.Count
    P v(1).Name
    P v(1).Text
    P v(1).Type
    P v(1).ErrorCode
    P v(1).Node.XPath
    P v(2).Name
    P v(2).Type
    P v(3).Text
    P v(3).Node.XPath
    P TypeName(v(1).Parent)
    P TypeName(v.Parent)
    P v(9).Name
    E
    P v(0).Name
    E
    P c.Errors.Count
    c.DocumentElement.FirstChild.Text = "new"
    P c.Errors.Count
    P c.Errors(1).Name
    v(1).Delete
    E
    P c.Errors.Count
    c.DocumentElement.LastChild.Text = "new"
    P c.Errors.Count
    v.Add Nothing, "x"
    E
    Errors = Done
End Function

Function ErrorsCleared() As String
    Dim c As CustomXMLPart, v As CustomXMLValidationErrors
    On Error Resume Next
    Set c = ThisWorkbook.CustomXMLParts.Add("<r a='1'><m><k/></m><n>t</n></r>")
    Set v = c.Errors
    v.Add c.DocumentElement.FirstChild, "First", "one"
    c.DocumentElement.LastChild.Text = "new"
    P v.Count
    c.DocumentElement.AppendChildNode "x"
    P v.Count
    c.DocumentElement.FirstChild.FirstChild.Text = "in"
    P v.Count
    v.Add c.DocumentElement.FirstChild, "First", "one"
    c.DocumentElement.FirstChild.Text = "in"
    P v.Count
    v.Add c.DocumentElement.FirstChild, "First", "one", False
    c.DocumentElement.FirstChild.Delete
    P v.Count
    P v(1).Node Is Nothing
    E
    v.Add c.DocumentElement, "", ""
    E
    P v.Count
    ErrorsCleared = Done
End Function

Function SimpleEvents() As String
    Dim l As New Plain, c As CustomXMLPart
    On Error Resume Next
    ThisWorkbook.CustomXMLParts.Add "<r a='1'><m/><n>t</n></r>"
    Set c = ThisWorkbook.CustomXMLParts(4)
    Set l.Part = c
    c.DocumentElement.AppendChildNode "x"
    Note "append"
    c.DocumentElement.FirstChild.Text = "t"
    Note "text"
    c.DocumentElement.FirstChild.Delete
    Note "delete"
    c.AddNode c.DocumentElement, "y"
    Note "add"
    l.Part.DocumentElement.AppendChildNode "x"
    Note "append at its own"
    SimpleEvents = Done
End Function

Function Schemas() As String
    Dim c As CustomXMLPart, s As CustomXMLSchemaCollection, m As CustomXMLSchema
    On Error Resume Next
    Set c = ThisWorkbook.CustomXMLParts.Add("<r xmlns='urn:none:here'/>")
    Set s = c.SchemaCollection
    P s Is Nothing
    P s.Count
    P TypeName(s)
    P TypeName(s.Parent)
    P s.Validate
    E
    Set m = s.Add("urn:none:here")
    E
    P m Is Nothing
    P s.Count
    P s(1).NamespaceURI
    E
    P s.NamespaceURI(1)
    E
    P s(1).Location
    E
    Set s = ThisWorkbook.CustomXMLParts(1).SchemaCollection
    P s.Count
    P s.NamespaceURI(1)
    P s(1).NamespaceURI
    P s(2).NamespaceURI
    P s(1).Location
    E
    P TypeName(s(1))
    P ThisWorkbook.CustomXMLParts.Add("<r/>").SchemaCollection.Count
    P ThisWorkbook.CustomXMLParts.Add("<r xmlns='urn:a' xmlns:b='urn:b'><b:c/></r>").SchemaCollection.Count
    P s(3).NamespaceURI
    E
    P ThisWorkbook.CustomXMLParts(2).SchemaCollection(1).NamespaceURI
    P ThisWorkbook.CustomXMLParts(3).SchemaCollection(1).NamespaceURI
    Schemas = Done
End Function

Function OwnSchemas() As String
    Dim s As CustomXMLSchemaCollection, m As CustomXMLSchema, c As CustomXMLPart
    On Error Resume Next
    Set s = New CustomXMLSchemaCollection
    E
    P s Is Nothing
    P s.Count
    E
    Set m = s.Add("urn:none:here")
    E
    P s.Count
    P s.Validate
    E
    Set c = ThisWorkbook.CustomXMLParts.Add("<r/>", s)
    E
    P c.SchemaCollection.Count
    P c.Errors.Count
    c.SchemaCollection = s
    E
    OwnSchemas = Done
End Function
'== Listener class
Option Explicit
Public WithEvents Parts As CustomXMLParts
Public WithEvents Part As CustomXMLPart

Private Sub Note(s As String)
    Heard = Heard & s & ";"
End Sub

Private Function Which(n As CustomXMLNode) As String
    If n Is Nothing Then Which = "-" Else Which = n.BaseName & "=" & n.Text
End Function

Private Sub Parts_PartAfterAdd(ByVal NewPart As CustomXMLPart)
    Note "add " & NewPart.XML
End Sub

Private Sub Parts_PartAfterLoad(ByVal Part As CustomXMLPart)
    Note "load " & Part.XML
End Sub

Private Sub Parts_PartBeforeDelete(ByVal OldPart As CustomXMLPart)
    Note "delete " & OldPart.XML
End Sub

Private Sub Part_NodeAfterInsert(ByVal NewNode As CustomXMLNode, ByVal InUndoRedo As Boolean)
    Note "insert " & Which(NewNode) & " " & InUndoRedo
End Sub

Private Sub Part_NodeAfterDelete(ByVal OldNode As CustomXMLNode, ByVal OldParentNode As CustomXMLNode, ByVal OldNextSibling As CustomXMLNode, ByVal InUndoRedo As Boolean)
    Note "delete " & Which(OldNode) & " " & Which(OldParentNode) & " " & Which(OldNextSibling)
End Sub

Private Sub Part_NodeAfterReplace(ByVal OldNode As CustomXMLNode, ByVal NewNode As CustomXMLNode, ByVal InUndoRedo As Boolean)
    Note "replace " & Which(OldNode) & " " & Which(NewNode)
End Sub
'== Plain class
Option Explicit
Public WithEvents Part As CustomXMLPart

Private Sub Part_NodeAfterInsert(ByVal NewNode As CustomXMLNode, ByVal InUndoRedo As Boolean)
    Heard = Heard & "insert;"
End Sub

Private Sub Part_NodeAfterDelete(ByVal OldNode As CustomXMLNode, ByVal OldParentNode As CustomXMLNode, ByVal OldNextSibling As CustomXMLNode, ByVal InUndoRedo As Boolean)
    Heard = Heard & "delete;"
End Sub

Private Sub Part_NodeAfterReplace(ByVal OldNode As CustomXMLNode, ByVal NewNode As CustomXMLNode, ByVal InUndoRedo As Boolean)
    Heard = Heard & "replace;"
End Sub
