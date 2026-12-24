' Each in a workbook of its own
' The nodes of custom XML parts: what they say, how they are found with XPath, and what changes at them.
Option Explicit

Private Sub E()
    If Err.Number <> 0 Then P "E" & Err.Number
    Err.Clear
End Sub

Private Function Part(Optional ByVal s As String) As CustomXMLPart
    If s = "" Then s = "<r a=""1"" b=""zwei""><x id=""1"">eins</x><x id=""2"">zwei<y/>drei</x><!--note--><?go on?><z><![CDATA[a<b]]></z></r>"
    Set Part = ThisWorkbook.CustomXMLParts.Add(s)
End Function

Private Sub Tell(n As CustomXMLNode)
    If n Is Nothing Then P "none": Exit Sub
    P n.NodeType
    P n.BaseName
    P n.NamespaceURI
    P n.NodeValue
    P n.Text
    P n.XPath
    P n.XML
    P n.HasChildNodes
    P n.ChildNodes.Count
    P n.Attributes.Count
End Sub

Private Sub Which(n As CustomXMLNode)
    If n Is Nothing Then P "none" Else P n.XPath
End Sub

Function Told() As String
    Dim c As CustomXMLPart, n As CustomXMLNode, a As CustomXMLNode
    On Error Resume Next
    Set c = Part
    Tell c.DocumentElement
    E
    For Each n In c.DocumentElement.ChildNodes
        Tell n
        E
    Next
    For Each a In c.DocumentElement.Attributes
        Tell a
        E
    Next
    Tell c.SelectSingleNode("/r/x[1]/text()")
    E
    Tell c.SelectSingleNode("/r/z/text()")
    E
    Told = Done
End Function

Function Walked() As String
    Dim c As CustomXMLPart, n As CustomXMLNode, d As CustomXMLNode
    On Error Resume Next
    Set c = Part
    Set n = c.DocumentElement
    Which n.FirstChild
    Which n.LastChild
    Which n.ParentNode
    E
    Tell n.ParentNode
    E
    Which n.NextSibling
    Which n.PreviousSibling
    Which n.FirstChild.NextSibling
    Which n.FirstChild.PreviousSibling
    Which n.FirstChild.ParentNode
    Which n.LastChild.PreviousSibling
    Which n.Attributes(1).ParentNode
    E
    Which n.Attributes(1).NextSibling
    E
    Which n.Attributes(1).FirstChild
    E
    P TypeName(n.Parent)
    P TypeName(n.OwnerDocument)
    P TypeName(n.OwnerPart)
    P TypeName(n.ChildNodes)
    P TypeName(n.ChildNodes.Parent)
    P n.ChildNodes(0) Is Nothing
    E
    P n.ChildNodes(9) Is Nothing
    E
    P n.ChildNodes(1) Is n.FirstChild
    P n.FirstChild Is n.FirstChild
    P n.OwnerPart Is c
    Set d = n.FirstChild
    P d.FirstChild.HasChildNodes
    P d.FirstChild.ChildNodes.Count
    P d.FirstChild.Attributes.Count
    E
    Walked = Done
End Function

Function Selected() As String
    Dim c As CustomXMLPart, v, s As CustomXMLNodes
    On Error Resume Next
    Set c = Part
    For Each v In Array("/r/x", "//x[@id=2]", "//@id", "//y/..", "/r/node()", "//x[last()]", "//x[contains(.,'ei')]", "count(//x)", "string(//x)", "//nothing", "", "/", "//", "x", "/r/x[position()<2]", "//*", "//x[@id='1'] | //z", "id('1')", "/r/x[text()='eins']", "/p:r", "//comment()", "//processing-instruction()", "/*[local-name()='r']", ".", "//x[", "$v")
        Set s = Nothing
        Set s = c.SelectNodes(CStr(v))
        E
        If s Is Nothing Then P "nothing" Else P s.Count: P s(1).XPath
        E
        P c.SelectSingleNode(CStr(v)) Is Nothing
        E
    Next
    With c.DocumentElement.FirstChild
        P .SelectNodes("x").Count
        P .SelectNodes("..").Count
        P .SelectNodes("/r").Count
        P .SelectNodes("@id").Count
        P .SelectNodes("following-sibling::*").Count
        P .SelectSingleNode("text()").Text
        E
    End With
    Selected = Done
End Function

Function Prefixed() As String
    Dim c As CustomXMLPart, m As CustomXMLPrefixMapping
    On Error Resume Next
    Set c = Part("<p:r xmlns:p=""urn:one"" xmlns=""urn:two"" xmlns:q=""urn:three""><s p:a=""1"" b=""2""/><q:t/><p:u xmlns:w=""urn:four""><w:v/></p:u></p:r>")
    P c.NamespaceManager.Count
    For Each m In c.NamespaceManager
        P m.Prefix
        P m.NamespaceURI
    Next
    P c.SelectNodes("/p:r").Count
    E
    P c.SelectNodes("//s").Count
    E
    P c.SelectNodes("//q:t").Count
    E
    P c.SelectNodes("//w:v").Count
    E
    c.NamespaceManager.AddNamespace "mine", "urn:two"
    E
    P c.SelectNodes("//mine:s").Count
    P c.SelectSingleNode("//mine:s").XPath
    P c.SelectSingleNode("//mine:s").Attributes(1).XPath
    P c.SelectSingleNode("//mine:s").Attributes(2).XPath
    P c.SelectSingleNode("//mine:s").XML
    P c.NamespaceManager.Count
    P c.NamespaceManager.LookupNamespace("mine")
    P c.NamespaceManager.LookupPrefix("urn:two")
    P c.NamespaceManager.LookupPrefix("urn:none")
    E
    P c.NamespaceManager.LookupNamespace("none")
    E
    P c.NamespaceManager(1).Prefix
    P c.NamespaceManager(99) Is Nothing
    E
    P c.NamespaceManager("mine").NamespaceURI
    E
    P TypeName(c.NamespaceManager.Parent)
    P TypeName(c.NamespaceManager(1).Parent)
    c.NamespaceManager.AddNamespace "mine", "urn:three"
    E
    P c.SelectNodes("//mine:t").Count
    c.NamespaceManager.AddNamespace "ns0", "urn:x"
    E
    c.NamespaceManager.AddNamespace "", "urn:x"
    E
    c.NamespaceManager.AddNamespace "xml", "urn:x"
    E
    P c.DocumentElement.LastChild.FirstChild.XPath
    P c.DocumentElement.LastChild.FirstChild.XML
    P c.DocumentElement.LastChild.XML
    P c.DocumentElement.BaseName
    P c.DocumentElement.NamespaceURI
    P c.DocumentElement.Attributes.Count
    Prefixed = Done
End Function

Function Written() As String
    Dim c As CustomXMLPart, n As CustomXMLNode
    On Error Resume Next
    Set c = Part
    c.SelectSingleNode("/r/x[1]").Text = "neu & <mehr>"
    E
    c.SelectSingleNode("/r/@a").Text = "9""'<"
    E
    c.SelectSingleNode("/r/@b").NodeValue = "8"
    E
    P c.XML
    c.SelectSingleNode("/r/x[2]").Text = "all"
    E
    P c.XML
    c.SelectSingleNode("/r/x[2]").NodeValue = "value"
    E
    c.SelectSingleNode("/r/x[2]/text()").NodeValue = "value"
    E
    c.SelectSingleNode("/r/comment()").NodeValue = "other"
    E
    c.SelectSingleNode("/r/comment()").Text = "third"
    E
    c.SelectSingleNode("/r/processing-instruction()").NodeValue = "off"
    E
    c.SelectSingleNode("/r/z/text()").NodeValue = "c>d"
    E
    P c.XML
    c.SelectSingleNode("/r/x[2]").Text = ""
    E
    c.DocumentElement.FirstChild.Text = "a" & vbCrLf & "b" & vbTab & "c"
    E
    P c.XML
    P c.DocumentElement.FirstChild.Text
    c.DocumentElement.Text = "only"
    E
    P c.XML
    Written = Done
End Function

Function Appended() As String
    Dim c As CustomXMLPart, r As CustomXMLNode, i As Long
    On Error Resume Next
    Set c = Part("<r><m/></r>")
    Set r = c.DocumentElement
    r.AppendChildNode "e"
    E
    r.AppendChildNode "f", "", msoCustomXMLNodeElement, "text"
    E
    r.AppendChildNode "g", "urn:g", msoCustomXMLNodeElement, "text"
    E
    r.AppendChildNode "h", "", msoCustomXMLNodeAttribute, "value"
    E
    r.AppendChildNode "i", "urn:i", msoCustomXMLNodeAttribute, "value"
    E
    r.AppendChildNode "h", "", msoCustomXMLNodeAttribute, "again"
    E
    r.AppendChildNode "", "", msoCustomXMLNodeText, "a<b"
    E
    r.AppendChildNode "", "", msoCustomXMLNodeCData, "a<b"
    E
    r.AppendChildNode "", "", msoCustomXMLNodeComment, "note"
    E
    r.AppendChildNode "pi", "", msoCustomXMLNodeProcessingInstruction, "do it"
    E
    r.AppendChildNode "d", "", msoCustomXMLNodeDocument, "x"
    E
    r.AppendChildNode "", "", msoCustomXMLNodeElement, "x"
    E
    r.AppendChildNode "1a", "", msoCustomXMLNodeElement, "x"
    E
    r.AppendChildNode "p:q", "", msoCustomXMLNodeElement, "x"
    E
    r.AppendChildNode
    E
    P c.XML
    r.FirstChild.AppendChildNode "in"
    E
    r.LastChild.AppendChildNode "in"
    E
    r.ParentNode.AppendChildNode "in"
    E
    r.ParentNode.AppendChildNode "", "", msoCustomXMLNodeComment, "end"
    E
    P c.XML
    For i = 1 To r.ChildNodes.Count
        P r.ChildNodes(i).XPath
    Next
    P r.Attributes(1).XPath
    P r.Attributes(2).XPath
    P r.Attributes(2).XML
    Appended = Done
End Function

Function Subtrees() As String
    Dim c As CustomXMLPart, r As CustomXMLNode
    On Error Resume Next
    Set c = Part("<r><m/><n/></r>")
    Set r = c.DocumentElement
    r.AppendChildSubtree "<t><u>1</u></t>"
    E
    r.AppendChildSubtree "<t xmlns='urn:t'><u>1</u></t>"
    E
    r.AppendChildSubtree "<a/><b/>"
    E
    r.AppendChildSubtree "text"
    E
    r.AppendChildSubtree "<!-- c -->"
    E
    r.AppendChildSubtree "<bad>"
    E
    r.AppendChildSubtree ""
    E
    r.InsertSubtreeBefore "<before/>", r.ChildNodes(2)
    E
    r.InsertSubtreeBefore "<last/>"
    E
    r.ChildNodes(1).InsertSubtreeBefore "<inside/>"
    E
    r.ReplaceChildSubtree "<new><x/></new>", r.ChildNodes(1)
    E
    r.ReplaceChildSubtree "<new2/>", r
    E
    P c.XML
    r.InsertNodeBefore "ins", "", msoCustomXMLNodeElement, "v", r.ChildNodes(1)
    E
    r.InsertNodeBefore "end", "", msoCustomXMLNodeElement, "v"
    E
    r.InsertNodeBefore "att", "", msoCustomXMLNodeAttribute, "v", r.ChildNodes(1)
    E
    r.InsertNodeBefore "bad", "", msoCustomXMLNodeElement, "v", r
    E
    r.ReplaceChildNode r.ChildNodes(2), "rep", "", msoCustomXMLNodeElement, "w"
    E
    r.ReplaceChildNode r.Attributes(1), "rat", "", msoCustomXMLNodeAttribute, "w"
    E
    r.ReplaceChildNode r.ChildNodes(1), "", "", msoCustomXMLNodeText, "txt"
    E
    P c.XML
    c.AddNode r, "added"
    E
    c.AddNode r, "added", "urn:a", r.ChildNodes(1), msoCustomXMLNodeElement, "y"
    E
    c.AddNode r, "o", "", , msoCustomXMLNodeAttribute, "y"
    E
    c.AddNode Nothing, "o"
    E
    P c.XML
    Subtrees = Done
End Function

Function Removed() As String
    Dim c As CustomXMLPart, r As CustomXMLNode, l As CustomXMLNodes
    On Error Resume Next
    Set c = Part
    Set r = c.DocumentElement
    Set l = r.ChildNodes
    P l.Count
    r.ChildNodes(1).Delete
    E
    P l.Count
    P r.ChildNodes.Count
    r.RemoveChild r.ChildNodes(1)
    E
    r.RemoveChild r
    E
    r.RemoveChild r.Attributes(1)
    E
    P c.XML
    r.Attributes(1).Delete
    E
    P c.XML
    Removed = Done
End Function

Function RemovedName() As String
    Dim c As CustomXMLPart, n As CustomXMLNode
    On Error Resume Next
    Set c = Part
    Set n = c.DocumentElement.ChildNodes(1)
    n.Delete
    P n.BaseName
    E
    P n.NodeType
    E
    P n.Text
    E
    P n.XML
    E
    RemovedName = Done
End Function

Function RemovedPlace() As String
    Dim c As CustomXMLPart, n As CustomXMLNode
    On Error Resume Next
    Set c = Part
    Set n = c.DocumentElement.ChildNodes(1)
    n.Delete
    P n.ParentNode Is Nothing
    E
    P n.NextSibling Is Nothing
    E
    P n.OwnerPart Is Nothing
    E
    RemovedPlace = Done
End Function

Function RemovedPath() As String
    Dim c As CustomXMLPart, n As CustomXMLNode
    On Error Resume Next
    Set c = Part
    Set n = c.DocumentElement.ChildNodes(1)
    n.Delete
    P n.XPath
    E
    RemovedPath = Done
End Function

Function RemovedText() As String
    Dim c As CustomXMLPart, n As CustomXMLNode
    On Error Resume Next
    Set c = Part
    Set n = c.DocumentElement.ChildNodes(1)
    n.Delete
    n.Text = "x"
    E
    P n.XML
    RemovedText = Done
End Function

Function RemovedTwice() As String
    Dim c As CustomXMLPart, n As CustomXMLNode
    On Error Resume Next
    Set c = Part
    Set n = c.DocumentElement.ChildNodes(1)
    n.Delete
    n.Delete
    E
    P c.XML
    RemovedTwice = Done
End Function

Function RemovedRoot() As String
    Dim c As CustomXMLPart
    On Error Resume Next
    Set c = Part
    c.DocumentElement.Delete
    E
    P c.XML
    E
    P c.DocumentElement Is Nothing
    E
    RemovedRoot = Done
End Function

Function Ordered() As String
    Dim c As CustomXMLPart
    On Error Resume Next
    Set c = Part("<r a=""1"" b=""2""/>")
    c.DocumentElement.AppendChildNode "x", "urn:x", msoCustomXMLNodeAttribute, "3"
    c.DocumentElement.AppendChildNode "y", "", msoCustomXMLNodeAttribute, "4"
    c.DocumentElement.AppendChildNode "z", "urn:z", msoCustomXMLNodeAttribute, "5"
    P c.XML
    Set c = Part("<r xmlns:p=""urn:p"" b=""2"" p:a=""1""><s b=""2"" p:a=""1""><t p:q=""1""/></s></r>")
    P c.DocumentElement.FirstChild.XML
    P c.DocumentElement.FirstChild.FirstChild.XML
    P c.DocumentElement.FirstChild.Attributes(2).XML
    P c.DocumentElement.FirstChild.Attributes(2).NamespaceURI
    P c.DocumentElement.FirstChild.Attributes(2).XPath
    P c.DocumentElement.FirstChild.Attributes(2).Attributes Is Nothing
    E
    c.DocumentElement.AppendChildNode "e", "urn:p"
    c.DocumentElement.AppendChildNode "f", "urn:p", msoCustomXMLNodeAttribute, "9"
    c.DocumentElement.AppendChildSubtree "<g xmlns='urn:p' h='1'><p:i xmlns:p='urn:p'/></g>"
    P c.XML
    P c.DocumentElement.ChildNodes(2).XPath
    Ordered = Done
End Function

Function Mixed() As String
    Dim c As CustomXMLPart, i As Long
    On Error Resume Next
    Set c = Part("<r>one<![CDATA[two]]>three<b/>four<!--c-->five</r>")
    For i = 1 To c.DocumentElement.ChildNodes.Count
        P c.DocumentElement.ChildNodes(i).XPath
        P c.DocumentElement.ChildNodes(i).NodeValue
    Next
    P c.DocumentElement.Text
    P c.SelectNodes("/r/text()").Count
    P c.SelectNodes("/r/text()")(1).XML
    P c.SelectNodes("/r/text()")(2).XML
    c.DocumentElement.Text = "a" & vbCr & "b" & vbLf & "c"
    P c.DocumentElement.Text
    P c.XML
    Set c = Part("<r> <a/>" & vbLf & "<b> </b> </r>")
    P c.DocumentElement.ChildNodes.Count
    P c.DocumentElement.ChildNodes(1).NodeType
    P c.DocumentElement.ChildNodes(1).NodeValue
    P c.DocumentElement.ChildNodes(1).XPath
    P c.DocumentElement.ChildNodes(3).NodeValue
    P c.DocumentElement.Text
    P c.SelectNodes("//text()").Count
    Set c = Part("<r><![CDATA[a]]>b</r>")
    P c.DocumentElement.ChildNodes.Count
    P c.DocumentElement.ChildNodes(1).NodeType
    P c.DocumentElement.ChildNodes(1).XPath
    P c.DocumentElement.ChildNodes(1).XML
    P c.DocumentElement.XML
    c.DocumentElement.ChildNodes(1).NodeValue = "c"
    E
    P c.DocumentElement.XML
    Set c = Part("<r>a<![CDATA[b]]></r>")
    c.DocumentElement.ChildNodes(1).Delete
    E
    P c.DocumentElement.XML
    Mixed = Done
End Function

Function ChangedInXml() As String
    Dim c As CustomXMLPart, i As Long
    On Error Resume Next
    Set c = Part("<r xmlns='urn:r'><a/></r>")
    c.DocumentElement.AppendChildNode "b", "urn:r"
    c.DocumentElement.AppendChildNode "c", ""
    c.DocumentElement.AppendChildNode "d"
    c.DocumentElement.AppendChildNode "e", "urn:e", msoCustomXMLNodeAttribute, "1"
    c.DocumentElement.AppendChildNode "f", "urn:e", msoCustomXMLNodeAttribute, "2"
    c.DocumentElement.AppendChildNode "g", "urn:e", msoCustomXMLNodeElement, "3"
    E
    P c.XML
    P c.NamespaceManager.Count
    For i = 1 To c.NamespaceManager.Count
        P c.NamespaceManager(i).Prefix & "=" & c.NamespaceManager(i).NamespaceURI
    Next
    For i = 1 To c.DocumentElement.ChildNodes.Count
        P c.DocumentElement.ChildNodes(i).XPath
        P c.DocumentElement.ChildNodes(i).NamespaceURI
    Next
    P c.DocumentElement.Attributes.Count
    P c.DocumentElement.Attributes(1).XPath
    ChangedInXml = Done
End Function
