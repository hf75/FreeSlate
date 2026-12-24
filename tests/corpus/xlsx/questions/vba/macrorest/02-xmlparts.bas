' Each in a workbook of its own
' Custom XML parts: which a workbook has, how they are added, found, loaded and deleted.
Option Explicit

Private Sub E()
    If Err.Number <> 0 Then P "E" & Err.Number
    Err.Clear
End Sub

Private Function Shape(ByVal s As String) As String
    Dim i As Long, c As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If c Like "[0-9A-F]" Then c = "X"
        If c Like "[a-f]" Then c = "x"
        If Not (c = "X" And Right$(Shape, 1) = "X") Then Shape = Shape & c
    Next
End Function

Function AtFirst() As String
    Dim c As CustomXMLPart, x As CustomXMLParts
    On Error Resume Next
    Set x = ThisWorkbook.CustomXMLParts
    P TypeName(x)
    P x.Count
    For Each c In x
        P c.NamespaceURI
        P c.BuiltIn
        P c.Id
        P c.DocumentElement.BaseName
        P c.Errors.Count
        P c.SchemaCollection.Count
        P c.NamespaceManager.Count
    Next
    P TypeName(x.Parent)
    P TypeName(x.Application)
    P x.Creator
    E
    AtFirst = Done
End Function

Function BuiltInText() As String
    Dim c As CustomXMLPart, n As CustomXMLNode, k As Long
    On Error Resume Next
    For Each c In ThisWorkbook.CustomXMLParts
        k = 0
        For Each n In c.DocumentElement.ChildNodes
            P n.BaseName
            P n.XPath
            k = k + 1
            If k > 25 Then Exit For
        Next
    Next
    E
    BuiltInText = Done
End Function

Function BuiltInKept() As String
    Dim c As CustomXMLPart
    On Error Resume Next
    Set c = ThisWorkbook.CustomXMLParts(1)
    c.Delete
    E
    P ThisWorkbook.CustomXMLParts.Count
    P c.LoadXML("<a/>")
    E
    P Len(c.XML) > 0
    ThisWorkbook.BuiltinDocumentProperties("Title") = "Hello"
    P c.SelectSingleNode("/*/*[local-name()='title']").Text
    E
    c.SelectSingleNode("/*/*[local-name()='title']").Text = "Changed"
    E
    P ThisWorkbook.BuiltinDocumentProperties("Title").Value
    ThisWorkbook.BuiltinDocumentProperties("Company") = "Firm"
    P ThisWorkbook.CustomXMLParts(2).SelectSingleNode("//*[local-name()='Company']").Text
    ThisWorkbook.CustomXMLParts(3).SelectSingleNode("//*[local-name()='Abstract']").Text = "Short"
    E
    P ThisWorkbook.CustomXMLParts(3).SelectSingleNode("//*[local-name()='Abstract']").Text
    c.DocumentElement.AppendChildNode "more"
    E
    c.DocumentElement.FirstChild.Delete
    E
    P c.DocumentElement.ChildNodes.Count
    BuiltInKept = Done
End Function

Function BuiltInXml() As String
    Dim c As CustomXMLPart, m As CustomXMLPrefixMapping
    On Error Resume Next
    ThisWorkbook.BuiltinDocumentProperties("Author") = "Somebody"
    ThisWorkbook.BuiltinDocumentProperties("Title") = "A & B"
    For Each c In ThisWorkbook.CustomXMLParts
        P c.XML
        For Each m In c.NamespaceManager
            P m.Prefix & "=" & m.NamespaceURI
        Next
    Next
    ThisWorkbook.CustomXMLParts(1).DocumentElement.Text = "x"
    E
    ThisWorkbook.CustomXMLParts(1).DocumentElement.FirstChild.AppendChildNode "x"
    E
    ThisWorkbook.CustomXMLParts(1).AddNode ThisWorkbook.CustomXMLParts(1).DocumentElement, "x"
    E
    ThisWorkbook.CustomXMLParts(1).DocumentElement.ReplaceChildNode ThisWorkbook.CustomXMLParts(1).DocumentElement.FirstChild, "x"
    E
    ThisWorkbook.CustomXMLParts(1).DocumentElement.AppendChildSubtree "<x/>"
    E
    P ThisWorkbook.CustomXMLParts(1).DocumentElement.FirstChild.HasChildNodes
    ThisWorkbook.CustomXMLParts(1).DocumentElement.FirstChild.FirstChild.NodeValue = "Nobody"
    E
    P ThisWorkbook.BuiltinDocumentProperties("Author").Value
    BuiltInXml = Done
End Function

Function Added() As String
    Dim c As CustomXMLPart, x As CustomXMLParts
    On Error Resume Next
    Set x = ThisWorkbook.CustomXMLParts
    Set c = x.Add("<a><b>1</b></a>")
    P x.Count
    P c.XML
    P Shape(c.Id)
    P Len(c.Id)
    P c.BuiltIn
    P c.NamespaceURI
    P TypeName(c.Parent)
    P c Is x(x.Count)
    P x(x.Count).Id = c.Id
    Set c = x.Add("<?xml version=""1.0"" encoding=""utf-8""?>" & vbCrLf & "<r xmlns=""urn:x"" q='1'>" & vbCrLf & "  <s/> <t></t>" & vbCrLf & "</r>")
    P c.XML
    P c.NamespaceURI
    Set c = x.Add("<p:r xmlns:p=""urn:x""><!-- c --><?pi data?><p:s p:a=""1"" b=""2&amp;&lt;""><![CDATA[a<b]]></p:s></p:r>")
    P c.XML
    P c.NamespaceURI
    P x.Add("<?xml version='1.0' standalone='yes'?><!--x-->" & vbLf & "<a>" & vbLf & "b" & vbCr & "c</a>" & vbLf & "<!--y-->").XML
    P x.Add("<a xmlns:p='urn:p' xmlns:q='urn:q' p:x='1' xmlns='urn:d'><p:b y='" & vbTab & "&#10;&gt;'/><!-- - --></a>").XML
    P x.Add("<a>&#13;&#10;&#9; &#160;]]&gt;</a>").XML
    P x.Add("<a> <b/> </a>").XML
    P x.Add("<a xml:space='preserve'> <b/> </a>").XML
    E
    Added = Done
End Function

Function AddedEmpty() As String
    Dim c As CustomXMLPart, x As CustomXMLParts
    On Error Resume Next
    Set x = ThisWorkbook.CustomXMLParts
    Set c = x.Add
    E
    P x.Count
    P c Is Nothing
    P c.XML
    E
    P c.NamespaceURI
    E
    P c.DocumentElement Is Nothing
    E
    P c.LoadXML("<a>x</a>")
    E
    P c.XML
    P x.Count
    P c.LoadXML("<b/>")
    E
    P c.XML
    AddedEmpty = Done
End Function

Function AddedWrong() As String
    Dim c As CustomXMLPart, x As CustomXMLParts, v
    On Error Resume Next
    Set x = ThisWorkbook.CustomXMLParts
    For Each v In Array("", " ", "a", "<a>", "<a/><b/>", "<a><b></a></b>", "<a b=1/>", "<!DOCTYPE a [<!ENTITY e 'x'>]><a>&e;</a>", " <a/>", "<a/> ", "<a>" & ChrW(228) & "</a>", "<a x='1' x='2'/>", "<p:a/>", "<a>&#1;</a>", "<a>&nbsp;</a>")
        Set c = Nothing
        Set c = x.Add(CStr(v))
        P Err.Number
        P Err.Description <> ""
        Err.Clear
        If Not c Is Nothing Then P c.XML
    Next
    P x.Count
    AddedWrong = Done
End Function

Function Found() As String
    Dim c As CustomXMLPart, x As CustomXMLParts, y As CustomXMLParts, s As String
    On Error Resume Next
    Set x = ThisWorkbook.CustomXMLParts
    x.Add "<a xmlns='urn:one'/>"
    Set c = x.Add("<b xmlns='urn:two'/>")
    x.Add "<c xmlns='urn:one'/>"
    s = c.Id
    P x.SelectByID(s).XML
    P x.SelectByID(LCase$(s)).XML
    E
    P x.SelectByID(Mid$(s, 2, 36)) Is Nothing
    E
    P x.SelectByID("nothing") Is Nothing
    E
    P x.SelectByID("{00000000-0000-0000-0000-000000000000}") Is Nothing
    E
    Set y = x.SelectByNamespace("urn:one")
    P y.Count
    P y(1).XML
    P y(2).XML
    P y(3).XML
    E
    P y(0).XML
    E
    P x(0).XML
    E
    P x("1").XML
    E
    P x(1.6).NamespaceURI
    E
    P x.SelectByNamespace("urn:none").Count
    P x.SelectByNamespace("").Count
    x.Add "<n/>"
    P x.SelectByNamespace("").Count
    P x("").XML
    E
    P x.SelectByNamespace("URN:ONE").Count
    P x("urn:one").XML
    E
    P x("urn:none") Is Nothing
    E
    P x(99) Is Nothing
    E
    P x("urn:two").XML
    x.Add "<d xmlns='urn:one'/>"
    P y.Count
    P TypeName(y.Parent)
    y.Add "<e xmlns='urn:one'/>"
    E
    P y.Count
    P x.Count
    Found = Done
End Function

Function Deleted() As String
    Dim c As CustomXMLPart, x As CustomXMLParts, n As CustomXMLNode, k As Long
    On Error Resume Next
    Set x = ThisWorkbook.CustomXMLParts
    k = x.Count
    Set c = x.Add("<a><b/></a>")
    Set n = c.DocumentElement
    c.Delete
    E
    P x.Count = k
    P c.XML
    E
    P Len(c.Id)
    E
    P c.DocumentElement Is Nothing
    E
    P n.BaseName
    E
    P n.OwnerPart Is Nothing
    E
    P n.XML
    E
    c.Delete
    E
    c.LoadXML "<c/>"
    E
    Deleted = Done
End Function

Function Loaded() As String
    Dim c As CustomXMLPart, x As CustomXMLParts, n As CustomXMLNode
    On Error Resume Next
    Set x = ThisWorkbook.CustomXMLParts
    Set c = x.Add("<a/>")
    c.Load "C:\there is none\of this.xml"
    E
    P c.LoadXML("<z/>")
    E
    P c.XML
    Set c = x.Add
    P c.LoadXML("<a>")
    E
    P c.LoadXML("<a/>")
    E
    P c.XML
    Loaded = Done
End Function

Function OtherBook() As String
    Dim b As Workbook, c As CustomXMLPart
    On Error Resume Next
    Set b = Workbooks.Add
    P b.CustomXMLParts.Count
    Set c = b.CustomXMLParts.Add("<a/>")
    P b.Saved
    b.Worksheets(1).Copy After:=b.Worksheets(1)
    P b.CustomXMLParts.Count
    b.Worksheets(1).Copy
    P ActiveWorkbook.CustomXMLParts.Count
    ActiveWorkbook.Close False
    b.Saved = True
    c.DocumentElement.Text = "x"
    P b.Saved
    b.Close False
    P c.XML
    E
    OtherBook = Done
End Function
