' Exporting XML maps: what can be exported, what is written of cells and tables, and the events around it.
'== Listener class
Option Explicit
Public WithEvents b As Workbook
Public WithEvents a As Application
Public Refuses As Boolean
Private Sub b_BeforeXmlExport(ByVal Map As XmlMap, ByVal Url As String, Cancel As Boolean)
    Tells "book before export " & Map.Name & " <" & Named(Url) & "> " & Cancel
    If Refuses Then Cancel = True
End Sub
Private Sub b_AfterXmlExport(ByVal Map As XmlMap, ByVal Url As String, ByVal Result As XlXmlExportResult)
    Tells "book after export " & Map.Name & " <" & Named(Url) & "> " & Result
End Sub
Private Sub b_BeforeXmlImport(ByVal Map As XmlMap, ByVal Url As String, ByVal IsRefresh As Boolean, Cancel As Boolean)
    Tells "book before import " & Map.Name & " <" & Named(Url) & "> " & IsRefresh & " " & Cancel
    If Refuses Then Cancel = True
End Sub
Private Sub b_AfterXmlImport(ByVal Map As XmlMap, ByVal IsRefresh As Boolean, ByVal Result As XlXmlImportResult)
    Tells "book after import " & Map.Name & " " & IsRefresh & " " & Result
End Sub
Private Sub a_WorkbookBeforeXmlExport(ByVal Wb As Workbook, ByVal Map As XmlMap, ByVal Url As String, Cancel As Boolean)
    Tells "application before export " & Map.Name & " <" & Named(Url) & "> " & Cancel
End Sub
Private Sub a_WorkbookAfterXmlExport(ByVal Wb As Workbook, ByVal Map As XmlMap, ByVal Url As String, ByVal Result As XlXmlExportResult)
    Tells "application after export " & Map.Name & " <" & Named(Url) & "> " & Result
End Sub
Private Sub a_WorkbookBeforeXmlImport(ByVal Wb As Workbook, ByVal Map As XmlMap, ByVal Url As String, ByVal IsRefresh As Boolean, Cancel As Boolean)
    Tells "application before import " & Map.Name & " <" & Named(Url) & "> " & IsRefresh & " " & Cancel
End Sub
Private Sub a_WorkbookAfterXmlImport(ByVal Wb As Workbook, ByVal Map As XmlMap, ByVal IsRefresh As Boolean, ByVal Result As XlXmlImportResult)
    Tells "application after import " & Map.Name & " " & IsRefresh & " " & Result
End Sub
Private Sub b_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Tells "book change " & Target.Address(0, 0)
End Sub
Private Sub b_SheetTableUpdate(ByVal Sh As Object, ByVal Target As TableObject)
    Tells "book table update"
End Sub
'== Questions
Option Explicit
Private Const Many = "maxOccurs=""unbounded"" "
Private Const Opt = "minOccurs=""0"" "
Private Const Nil = "nillable=""true"" "

Public Sub Tells(s As String)
    T "  [" & s & "]"
End Sub

' The name of a file without its folder.
Public Function Named(Url As String) As String
    Named = Mid(Url, InStrRev(Url, "\") + 1)
End Function

Private Function Sch(body As String, Optional more As String = "") As String
    Sch = "<xs:schema xmlns:xs=""http://www.w3.org/2001/XMLSchema"" " & more & ">" & body & "</xs:schema>"
End Function

Private Function El(name As String, typ As String, Optional more As String = "") As String
    El = "<xs:element name=""" & name & """ type=""xs:" & typ & """ " & more & "/>"
End Function

Private Function Cx(name As String, inner As String, Optional more As String = "", Optional atts As String = "") As String
    Cx = "<xs:element name=""" & name & """ " & more & "><xs:complexType><xs:sequence>" & inner & "</xs:sequence>" & atts & "</xs:complexType></xs:element>"
End Function

' Whether a map can be exported, what the export says of it, and its text.
Private Sub X(what As String, m As Object)
    Dim t1 As String, r, f, n As Long
    On Error Resume Next
    f = m.IsExportable
    If Err.Number <> 0 Then T what & " IsExportable E" & Err.Number: Err.Clear
    r = "none"
    r = m.ExportXml(t1)
    n = Err.Number: Err.Clear
    If n <> 0 Then T what & " " & CLng(f) & " E" & n Else T what & " " & CLng(f) & " " & r & " " & Flat(t1)
End Sub

Private Function Flat(s As String) As String
    Flat = Replace(Replace(Replace(s, vbCr, "\r"), vbLf, "\n"), vbTab, "\t")
End Function

Private Sub Ask(what As String, xsd As String, ParamArray places())
    Dim wb As Workbook, ws As Worksheet, m As Object, p, parts, i, n, r, lo As ListObject, c
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set m = wb.XmlMaps.Add(xsd, "r")
    If Err.Number <> 0 Then T what & " add E" & Err.Number: Err.Clear: wb.Close False: Exit Sub
    n = 0
    For Each p In places
        parts = Split(p, " ")
        If InStr(parts(0), ":") > 0 Then
            Set r = ws.Range(parts(0))
            Set lo = ws.ListObjects.Add(1, r, , 1)
            For i = 1 To UBound(parts)
                If parts(i) <> "-" Then lo.ListColumns(i).XPath.SetValue m, parts(i)
                If Err.Number <> 0 Then T what & " bind " & parts(i) & " E" & Err.Number: Err.Clear
            Next
            For Each c In lo.DataBodyRange.Cells
                n = n + 1: c.Value = n
            Next
        Else
            ws.Range(parts(0)).XPath.SetValue m, parts(1), , False
            If Err.Number <> 0 Then T what & " bind " & parts(1) & " E" & Err.Number: Err.Clear
            n = n + 1: ws.Range(parts(0)).Value = n
        End If
    Next
    X what, m
    wb.Close False
End Sub

Private Sub Vals(what As String, xsd As String, ParamArray places())
    Dim wb As Workbook, ws As Worksheet, m As Object, p, parts, i, n, r, lo As ListObject, c, v
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set m = wb.XmlMaps.Add(xsd, "r")
    If Err.Number <> 0 Then T what & " add E" & Err.Number: Err.Clear: wb.Close False: Exit Sub
    For Each p In places
        v = Split(p, "|")
        parts = Split(v(0), " ")
        If InStr(parts(0), ":") > 0 Then
            Set r = ws.Range(parts(0))
            Set lo = ws.ListObjects.Add(1, r, , 1)
            For i = 1 To UBound(parts)
                If parts(i) <> "-" Then lo.ListColumns(i).XPath.SetValue m, parts(i)
                If Err.Number <> 0 Then T what & " bind " & parts(i) & " E" & Err.Number: Err.Clear
            Next
            n = 0
            For Each c In lo.DataBodyRange.Cells
                n = n + 1
                If n <= UBound(v) Then If v(n) <> "" Then c.FormulaLocal = v(n)
            Next
        Else
            ws.Range(parts(0)).XPath.SetValue m, parts(1), , False
            If Err.Number <> 0 Then T what & " bind " & parts(1) & " E" & Err.Number: Err.Clear
            If UBound(v) > 0 Then If v(1) <> "" Then ws.Range(parts(0)).FormulaLocal = v(1)
        End If
    Next
    X what, m
    wb.Close False
End Sub

Function What_Can_Be() As String
    Dim list As String
    list = Sch(Cx("r", El("s", "int") & Cx("x", El("y", "int") & El("z", "int") & Cx("i", El("j", "int") & El("k", "int"), Many), Many) & El("e", "int")))
    Ask "cells", list, "A1 /r/s", "A2 /r/e"
    Ask "table x", list, "A3:B5 /r/x/y /r/x/z"
    Ask "cells and table x", list, "A1 /r/s", "A3:B5 /r/x/y /r/x/z", "A8 /r/e"
    Ask "inner list alone", list, "A3:B5 /r/x/i/j /r/x/i/k"
    Ask "inner list with outer", list, "A3:B5 /r/x/y /r/x/i/j"
    Ask "inner and outer lists apart", list, "A3:B5 /r/x/y /r/x/z", "D3:E5 /r/x/i/j /r/x/i/k"
    Ask "siblings in two tables", list, "A3:A5 /r/x/y", "D3:D5 /r/x/z"
    Ask "single within table", list, "A3:B5 /r/s /r/x/y"
    Ask "single alone in table", list, "A3:A5 /r/s"
    Ask "repeating in a cell", list, "A3 /r/x/y"
    Ask "free column between", list, "A3:C5 /r/x/y - /r/x/z"
    Ask "free table column first", list, "A3:C5 - /r/x/y /r/x/z"
    Ask "other order", list, "A3:B5 /r/x/z /r/x/y"
    list = Sch(Cx("r", Cx("x", El("y", "int"), Many) & Cx("w", El("v", "int"), Many)))
    Ask "two lists", list, "A3:A5 /r/x/y", "C3:C6 /r/w/v"
    Ask "two lists in one", list, "A3:B5 /r/x/y /r/w/v"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:choice>" & El("s", "int") & El("t", "int") & "</xs:choice></xs:complexType></xs:element>")
    Ask "choice", list, "A1 /r/s"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:all>" & El("s", "int") & El("t", "int") & "</xs:all></xs:complexType></xs:element>")
    Ask "all", list, "A1 /r/t", "A2 /r/s"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:sequence maxOccurs=""unbounded"">" & El("s", "int") & El("t", "int") & "</xs:sequence></xs:complexType></xs:element>")
    Ask "sequence Many of two", list, "A3:B5 /r/s /r/t"
    Ask "sequence Many of two, one bound", list, "A3:A5 /r/s"
    Ask "sequence Many of two, two tables", list, "A3:A5 /r/s", "C3:C5 /r/t"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:sequence maxOccurs=""unbounded"">" & El("s", "int") & "</xs:sequence></xs:complexType></xs:element>")
    Ask "sequence Many of one", list, "A3:A5 /r/s"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:sequence><xs:choice maxOccurs=""unbounded"">" & El("s", "int") & El("t", "int") & "</xs:choice></xs:sequence></xs:complexType></xs:element>")
    Ask "choice many", list, "A3:A5 /r/s"
    list = Sch(Cx("r", El("s", "int", "maxOccurs=""3""") & El("t", "int", Many)))
    Ask "plain repeating", list, "A3:A7 /r/s"
    Ask "plain repeating two tables", list, "A3:A7 /r/s", "C3:C4 /r/t"
    Ask "plain repeating one table", list, "A3:B7 /r/s /r/t"
    What_Can_Be = Done
End Function

Function More_That_Can() As String
    Dim list As String
    list = Sch(Cx("r", Cx("x", El("y", "int") & Cx("g", El("h", "int") & Cx("k", El("l", "int"), Many)) & Cx("q", El("p", "int")), Many)))
    Ask "nested single", list, "A3:C5 /r/x/y /r/x/g/h /r/x/q/p"
    Ask "nested single, inner only", list, "A3:B5 /r/x/g/h /r/x/q/p"
    Ask "nested list in g", list, "A3:A5 /r/x/g/k/l"
    Ask "nested list with y", list, "A3:B5 /r/x/y /r/x/g/k/l"
    list = Sch(Cx("r", Cx("m", Cx("x", El("y", "int"), Many) & El("n", "int")) & Cx("o", El("n", "int"), "minOccurs=""0""")))
    Ask "list deeper", list, "A3:A5 /r/m/x/y"
    Ask "list deeper with cells", list, "A3:A5 /r/m/x/y", "A8 /r/m/n", "A9 /r/o/n"
    Ask "optional parent", list, "A9 /r/o/n"
    ' text of an element with attributes, itself and elements beside
    list = Sch("<xs:element name=""r""><xs:complexType><xs:sequence><xs:element name=""x"" maxOccurs=""unbounded""><xs:complexType><xs:simpleContent><xs:extension base=""xs:int""><xs:attribute name=""a"" type=""xs:int""/><xs:attribute name=""b"" type=""xs:int"" use=""required""/></xs:extension></xs:simpleContent></xs:complexType></xs:element></xs:sequence><xs:attribute name=""c"" type=""xs:int""/></xs:complexType></xs:element>")
    Ask "simple content", list, "A3:C5 /r/x /r/x/@a /r/x/@b", "A8 /r/@c"
    Ask "attribute only", list, "A8 /r/@c"
    ' groups, references, recursion, any, abstract, substitution, mixed
    list = Sch("<xs:element name=""r""><xs:complexType><xs:sequence><xs:group ref=""g""/><xs:element ref=""q""/></xs:sequence></xs:complexType></xs:element><xs:group name=""g""><xs:sequence>" & El("s", "int") & El("t", "int") & "</xs:sequence></xs:group>" & El("q", "int"))
    Ask "group and reference", list, "A1 /r/s", "A2 /r/t", "A3 /r/q"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:sequence>" & El("s", "int") & "<xs:any minOccurs=""0""/></xs:sequence><xs:anyAttribute/></xs:complexType></xs:element>")
    Ask "any", list, "A1 /r/s"
    list = Sch("<xs:element name=""r""><xs:complexType mixed=""true""><xs:sequence>" & El("s", "int") & "</xs:sequence></xs:complexType></xs:element>")
    Ask "mixed", list, "A1 /r/s"
    Ask "mixed itself", list, "A1 /r"
    list = Sch("<xs:element name=""r"" type=""T""/><xs:complexType name=""T""><xs:sequence>" & El("s", "int") & "<xs:element name=""r"" type=""T"" minOccurs=""0""/></xs:sequence></xs:complexType>")
    Ask "recursive", list, "A1 /r/s", "A2 /r/r/s"
    list = Sch("<xs:element name=""r"" type=""xs:int""/>")
    Ask "root itself", list, "A1 /r"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:complexContent><xs:extension base=""B""><xs:sequence>" & El("t", "int") & "</xs:sequence></xs:extension></xs:complexContent></xs:complexType></xs:element><xs:complexType name=""B""><xs:sequence>" & El("s", "int") & "</xs:sequence></xs:complexType>")
    Ask "extension", list, "A1 /r/t", "A2 /r/s"
    list = Sch(Cx("r", El("s", "int", "fixed=""7""") & El("t", "int", "default=""8""") & El("u", "int", "minOccurs=""0"" default=""9""")))
    Ask "fixed and default", list, "A1 /r/s", "A2 /r/t", "A3 /r/u"
    ' namespaces
    list = "<xs:schema xmlns:xs=""http://www.w3.org/2001/XMLSchema"" targetNamespace=""urn:a"" elementFormDefault=""qualified"">" & Cx("r", El("s", "int") & Cx("x", El("y", "int"), Many), , "<xs:attribute name=""c"" type=""xs:int""/>") & "</xs:schema>"
    Ask "namespace", list, "A1 /ns1:r/ns1:s", "A3:A5 /ns1:r/ns1:x/ns1:y", "A8 /ns1:r/@c"
    list = "<xs:schema xmlns:xs=""http://www.w3.org/2001/XMLSchema"" targetNamespace=""urn:a"" attributeFormDefault=""qualified"">" & Cx("r", El("s", "int") & Cx("x", El("y", "int"), Many), , "<xs:attribute name=""c"" type=""xs:int""/>") & "</xs:schema>"
    Ask "namespace of the root", list, "A1 /ns1:r/s", "A3:A5 /ns1:r/x/y", "A8 /ns1:r/@ns1:c"
    More_That_Can = Done
End Function

Function Empty_Cells() As String
    Dim list As String
    list = Sch(Cx("r", El("s", "int", "nillable=""true""") & El("t", "string", "nillable=""true""") & El("u", "int", Opt & "nillable=""true""") & El("v", "string", Opt)))
    Vals "nil all empty", list, "A1 /r/s", "A2 /r/t", "A3 /r/u", "A4 /r/v"
    Vals "nil optional empty", list, "A1 /r/s|1", "A2 /r/t|x", "A3 /r/u", "A4 /r/v"
    Vals "nil two", list, "A2 /r/t", "A4 /r/v|y"
    Vals "optional alone and empty", list, "A3 /r/u"
    Vals "empty texts", list, "A1 /r/s|=""""", "A2 /r/t|=""""", "A3 /r/u|=""""", "A4 /r/v|="""""
    list = Sch(Cx("r", Cx("x", El("y", "int", Opt) & El("z", "string", Opt & "nillable=""true"""), Many & " " & Opt, "<xs:attribute name=""a"" type=""xs:int""/>") & Cx("p", El("n", "int", Opt) & Cx("q", El("m", "int")), Opt)))
    Vals "blank rows optional", list, "A3:C6 /r/x/@a /r/x/y /r/x/z|1|2|x||||3"
    Vals "blank rows and empty parent", list, "A3:C6 /r/x/@a /r/x/y /r/x/z|1|2|x||||3", "A8 /r/p/n", "A9 /r/p/q/m"
    Vals "empty parent alone", list, "A8 /r/p/n", "A9 /r/p/q/m"
    Vals "empty parent alone 2", list, "A8 /r/p/n"
    Vals "table with no values", list, "A3:C4 /r/x/@a /r/x/y /r/x/z"
    Vals "table with no values and a cell", list, "A3:C4 /r/x/@a /r/x/y /r/x/z", "A8 /r/p/n|5"
    Vals "two cells of a repeating element", list, "A1 /r/x/y|1", "A2 /r/x/z|2"
    Vals "cell and column of a repeating element", list, "A1 /r/x/y|1", "A3:A5 /r/x/z|2|3"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:sequence>" & El("s", "int") & "<xs:choice>" & El("t", "int") & Cx("w", El("v", "int")) & "</xs:choice></xs:sequence></xs:complexType></xs:element>")
    Vals "beside a choice", list, "A1 /r/s|1"
    Vals "within a choice", list, "A1 /r/w/v|1"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:sequence>" & El("s", "int") & "<xs:choice maxOccurs=""unbounded"">" & El("t", "int") & "</xs:choice></xs:sequence></xs:complexType></xs:element>")
    Vals "choice of one", list, "A1:A3 /r/t|1|2"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:sequence>" & El("s", "int") & "<xs:sequence maxOccurs=""2"">" & El("t", "int") & El("u", "int") & "</xs:sequence></xs:sequence></xs:complexType></xs:element>")
    Vals "inner sequence twice", list, "A1:A3 /r/t|1|2"
    Vals "beside an inner sequence twice", list, "A1 /r/s|1"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:sequence>" & El("s", "int") & "<xs:sequence minOccurs=""0"">" & El("t", "int") & El("u", "int") & "</xs:sequence></xs:sequence></xs:complexType></xs:element>")
    Vals "inner sequence optional", list, "A1 /r/s|1", "A2 /r/t"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:sequence>" & El("s", "int") & "<xs:group ref=""g"" maxOccurs=""2""/></xs:sequence></xs:complexType></xs:element><xs:group name=""g""><xs:sequence>" & El("t", "int") & "</xs:sequence></xs:group>")
    Vals "group twice of one", list, "A1 /r/s|1", "A3:A5 /r/t|1|2"
    Empty_Cells = Done
End Function

Function Further_Cells() As String
    Dim list As String
    list = Sch(Cx("r", Cx("x", El("y", "int"), Nil) & Cx("w", El("v", "int"), Nil & Opt) & Cx("u", El("t", "int"), Nil & Many)))
    Vals "parent nillable", list, "A1 /r/x/y|1"
    Vals "parent nillable, empty", list, "A1 /r/x/y"
    Vals "parent nillable and optional, empty", list, "A1 /r/w/v"
    Vals "repeating nillable, empty", list, "A1:A3 /r/u/t|1"
    list = Sch(Cx("r", El("s", "int"), Nil))
    Vals "root nillable", list, "A1 /r/s|1"
    Vals "root nillable and empty", list, "A1 /r/s"
    list = Sch(Cx("r", El("s", "int", Opt & Nil) & El("t", "int", Opt) & El("u", "int", Nil) & El("v", "int")))
    Vals "errors", list, "A1 /r/s|=1/0", "A2 /r/t|=1/0", "A3 /r/u|=1/0", "A4 /r/v|=1/0"
    list = "<xs:schema xmlns:xs=""http://www.w3.org/2001/XMLSchema"" targetNamespace=""urn:a"" elementFormDefault=""qualified"">" & Cx("r", El("s", "int", Nil)) & "</xs:schema>"
    Vals "namespace and nil", list, "A1 /ns1:r/ns1:s"
    list = Sch(Cx("r", El("s", "int", Opt) & Cx("x", El("y", "int") & Cx("i", El("j", "int"), Many), Many)))
    Vals "cell of two repeating", list, "A1 /r/x/i/j|1"
    Vals "cell of two repeating beside", list, "A1 /r/x/i/j|1", "A2 /r/x/y|2"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:sequence maxOccurs=""unbounded""><xs:sequence>" & El("s", "int") & "</xs:sequence></xs:sequence></xs:complexType></xs:element>")
    Vals "sequence in a sequence of many", list, "A1:A3 /r/s|1|2"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:sequence><xs:sequence maxOccurs=""unbounded"">" & Cx("x", El("y", "int") & El("z", "int")) & "</xs:sequence></xs:sequence></xs:complexType></xs:element>")
    Vals "sequence of Many of one with children", list, "A1:B3 /r/x/y /r/x/z|1|2|3|4"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:sequence maxOccurs=""unbounded"">" & El("s", "int", Many) & "</xs:sequence></xs:complexType></xs:element>")
    Vals "Many of many", list, "A1:A3 /r/s|1|2"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:sequence>" & El("s", "int", "maxOccurs=""0"" minOccurs=""0""") & El("t", "int", "maxOccurs=""1""") & "</xs:sequence></xs:complexType></xs:element>")
    Vals "never", list, "A1 /r/s|1", "A2 /r/t|2"
    list = "<r><a>1</a><x k=""1""><b>2</b></x><x k=""2""><b>3</b><c>4</c></x></r>"
    Vals "from a document", list, "A1 /r/a|5", "A3:C5 /r/x/@k /r/x/b /r/x/c|1|2||2|3|4"
    Vals "from a document, empty", list, "A1 /r/a", "A3:C5 /r/x/@k /r/x/b /r/x/c|1|2"
    list = "<r xmlns=""urn:a"" xmlns:b=""urn:b""><a>1</a><b:x k=""1""><b:y>2</b:y></b:x><b:x b:k=""1""><b:y>2</b:y></b:x></r>"
    Vals "from a document with two namespaces", list, "A1 /ns1:r/ns1:a|5", "A3:C5 /ns1:r/ns2:x/@k /ns1:r/ns2:x/ns2:y /ns1:r/ns2:x/@ns2:k|1|2||2|3|4"
    Further_Cells = Done
End Function

Function Tables_Without_Rows() As String
    Dim wb As Workbook, ws As Worksheet, m As Object, lo As ListObject
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set m = wb.XmlMaps.Add(Sch(Cx("r", El("s", "int") & Cx("x", El("y", "int"), "maxOccurs=""unbounded"""))))
    ws.Range("A1").XPath.SetValue m, "/r/s"
    ws.Range("A3").XPath.SetValue m, "/r/x/y", , True
    X "cell and waiting table", m
    ws.Range("A1").Value = 3
    X "cell with a value and waiting table", m
    ws.Range("A1").XPath.Clear
    X "waiting table alone", m
    ws.Range("A4").Value = 5
    X "a first value", m
    ws.ListObjects(1).DataBodyRange.ClearContents
    X "cleared", m
    ws.ListObjects(1).DataBodyRange.Delete
    X "deleted", m
    T ws.ListObjects(1).Range.Address & " " & (ws.ListObjects(1).InsertRowRange Is Nothing) & " " & (ws.ListObjects(1).DataBodyRange Is Nothing)
    wb.Close False
    Tables_Without_Rows = Done
End Function

Private Sub Texts(what As String, m As Object)
    Dim t1 As String, r, e, o
    On Error Resume Next
    r = m.ExportXml(t1)
    If Err.Number <> 0 Then T what & " E" & Err.Number: Err.Clear: Exit Sub
    o = ""
    For Each e In Split(t1, "<e")
        If InStr(e, ">") > 0 And InStr(e, "?xml") = 0 Then o = o & " | " & Left(e, 4) & " " & Replace(Replace(Mid(e, InStr(e, ">") + 1, InStr(e & "</", "</") - InStr(e, ">") - 1), vbLf, "\n"), vbCr, "\r")
    Next
    T what & " " & r & o
End Sub

Function Values() As String
    Dim list As String, ws As Worksheet, wb As Workbook, m As Object, i, v, typ
    On Error Resume Next
    list = ""
    For Each typ In Array("string", "decimal", "int", "double", "boolean", "date", "time", "dateTime", "gYear", "gMonth", "gDay", "gYearMonth", "gMonthDay", "anyType", "token", "base64Binary", "duration", "float", "ID", "anyURI")
        list = list & El("e" & typ, CStr(typ))
    Next
    list = Sch(Cx("r", list))
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set m = wb.XmlMaps.Add(list)
    i = 0
    For Each typ In Array("string", "decimal", "int", "double", "boolean", "date", "time", "dateTime", "gYear", "gMonth", "gDay", "gYearMonth", "gMonthDay", "anyType", "token", "base64Binary", "duration", "float", "ID", "anyURI")
        i = i + 1
        ws.Cells(i, 1).XPath.SetValue m, "/r/e" & typ
        ws.Cells(i, 1).NumberFormat = "General"
    Next
    If Err.Number <> 0 Then T "bind E" & Err.Number: Err.Clear
    For Each v In Array("=1/0", "=NA()", "=TRUE", "=1.5", "=46053", "=46053.75", "=-1", "=-1.25", "=1E-10", "=1.23456789012345E+25", "=1/3", "=123456789.123456", "=60", "=59", "=61", "=1", "=0", "=2958466", "=46053.999999", "=46053.9999999999", "=0.1+0.7", "=1E+300", "=1.5E-300", "=""a""&CHAR(10)&""b""", "="" x  y """, "=""1""", "=""2026-01-31""", "=""true""")
        ws.Range("A1:A20").Formula = v
        If Err.Number <> 0 Then T "set " & v & " E" & Err.Number: Err.Clear
        Texts CStr(v), m
    Next
    ws.Range("A1:A20").Formula = "=46053.75"
    ws.Range("A1:A20").NumberFormat = "dd.mm.yyyy hh:mm": Texts "as a date", m
    ws.Range("A1:A20").NumberFormat = "0.0": Texts "with a decimal", m
    ws.Range("A1:A20").NumberFormat = "@": Texts "as text", m
    ws.Range("A1:A20").NumberFormat = "h:mm": Texts "as time", m
    ws.Range("A1:A20").NumberFormat = "0%": Texts "as percent", m
    wb.Close False
    Values = Done
End Function

Function Further_Values() As String
    Dim list As String, ws As Worksheet, wb As Workbook, m As Object, i, v, typ, all
    On Error Resume Next
    all = Array("byte", "integer", "long", "negativeInteger", "nonNegativeInteger", "nonPositiveInteger", "positiveInteger", "short", "unsignedByte", "unsignedInt", "unsignedLong", "unsignedShort", "hexBinary", "QName", "language", "Name", "NMTOKEN", "normalizedString", "IDREFS", "date", "gYear", "gMonth", "gDay", "time", "dateTime")
    For Each typ In all
        list = list & "<xs:element name=""e" & typ & """ type=""xs:" & typ & """/>"
    Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set m = wb.XmlMaps.Add(Sch(Cx("r", list)))
    For Each typ In all
        i = i + 1
        ws.Cells(i, 1).XPath.SetValue m, "/r/e" & typ
        ws.Cells(i, 1).NumberFormat = "General"
    Next
    If Err.Number <> 0 Then T "bind E" & Err.Number: Err.Clear
    For Each v In Array("=1E+25", "=1E-6", "=1E+21", "=1E+20", "=1E-9", "=12345678901234567", "=9999", "=10000", "=-9999", "=-10000", "=-999", "=12", "=13", "=31", "=32", "=-657434", "=-657435", "=-693593", "=-693594", "=2958465", "=2958465.9999999999", "=2958465.99999999", "=100", "=1/7", "=123456789012345678")
        ws.Range("A1:A25").Formula = v
        If Err.Number <> 0 Then T "set " & v & " E" & Err.Number: Err.Clear
        Texts CStr(v), m
    Next
    wb.Date1904 = True
    ws.Range("A1:A25").Formula = "=100.5"
    Texts "1904", m
    wb.Close False
    Further_Values = Done
End Function

' One type at a time: whether a value is one of it.
Function Fits_By_Type() As String
    Dim ws As Worksheet, wb As Workbook, m As Object, v, w, t1 As String, o As String, r
    On Error Resume Next
    For Each v In Array("byte|127|128|-128|-129|1.5", "unsignedByte|0|255|256|-1", "short|32767|32768", "unsignedShort|65535|65536", "int|2147483647|2147483648|1.5|=TRUE|'5|'x", "unsignedInt|4294967295|4294967296", _
        "long|1E+18|1E+19", "unsignedLong|1E+19|1E+20", "integer|1E+20|0.5", "negativeInteger|-1|0", "nonPositiveInteger|0|1", "nonNegativeInteger|0|-1", "positiveInteger|1|0", _
        "decimal|1.5|1E-10|1E+20|'x", "double|1.5|1E+300|'INF|'x", "float|1.5|1E+300", "boolean|=TRUE|1|0|2|'true|'x", "string|1|'x|=TRUE", "date|1|60|0|46053.5|=TRUE|'2026-01-31|'2026-01-31Z|'x", _
        "time|0.5|46053.5|-1|'10:30:00|'x", "dateTime|0.5|60|'2026-01-31T10:30:00|'x", "gYear|2026|1|0|10000|'2026", "gMonth|4|13|0|'--04|'--04--", "gDay|7|32|'---07", "gYearMonth|46053|'2026-01", "gMonthDay|46053|'--01-31", _
        "language|'de|'de-DE|1|'x y|'abcdefghi", "Name|'a|'a:b|1|'a b", "NCName|'a|'a:b|'1a", "NMTOKEN|1|'a b|'a:b", "NMTOKENS|'a b", "QName|'a|'a:b|'a:b:c|1", "ID|'a|1", "hexBinary|'0F|'0g|12|123", _
        "base64Binary|'YWJj|'YWJ|1234|1", "duration|'P1Y|'P|'PT1H|'P1H|'P1Y2M3DT4H5M6.7S|'-P1D|1", "anyURI|'a b|1|'http://x/%", "token|'a  b|1", "normalizedString|'a  b|1")
        w = Split(v, "|")
        Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
        Set m = wb.XmlMaps.Add(Sch(El("r", CStr(w(0)))))
        ws.Range("A1").XPath.SetValue m, "/r"
        o = w(0)
        For r = 1 To UBound(w)
            ws.Range("A1").NumberFormat = "General"
            If Left(w(r), 1) = "'" Then ws.Range("A1").Value = w(r) Else ws.Range("A1").Formula = "=" & Replace(w(r), "=", "")
            t1 = ""
            o = o & " | " & w(r) & " " & m.ExportXml(t1)
            If Err.Number <> 0 Then o = o & " E" & Err.Number: Err.Clear
        Next
        T o
        wb.Close False
    Next
    Fits_By_Type = Done
End Function

' Types of the schema's own: lists of values, patterns, lengths and bounds, lists and unions.
Function Fits_Own_Types() As String
    Dim ws As Worksheet, wb As Workbook, m As Object, v, w, t1 As String, o As String, r
    On Error Resume Next
    For Each v In Array("<xs:restriction base='xs:string'><xs:enumeration value='a'/><xs:enumeration value='b'/></xs:restriction>|'a|'c|'", "<xs:restriction base='xs:int'><xs:minInclusive value='1'/><xs:maxExclusive value='5'/></xs:restriction>|1|0|5|4", _
        "<xs:restriction base='xs:string'><xs:pattern value='[A-Z]{2}\d+'/></xs:restriction>|'AB1|'A1|'AB1x|'xAB1", "<xs:restriction base='xs:string'><xs:minLength value='2'/><xs:maxLength value='3'/></xs:restriction>|'a|'ab|'abcd|12", _
        "<xs:restriction base='xs:string'><xs:length value='2'/></xs:restriction>|'a|'ab", "<xs:restriction base='xs:decimal'><xs:totalDigits value='4'/><xs:fractionDigits value='2'/></xs:restriction>|12.34|1.234|12345|1.5", _
        "<xs:list itemType='xs:int'/>|'1 2 3|'1 x|1", "<xs:union memberTypes='xs:int xs:boolean'/>|1|'true|'x|=TRUE", "<xs:restriction base='xs:date'><xs:minInclusive value='2026-01-01'/></xs:restriction>|46053|46000", _
        "<xs:restriction base='xs:string'><xs:pattern value='a|b'/><xs:pattern value='c'/></xs:restriction>|'a|'c|'d|'ac", "<xs:restriction base='xs:int'><xs:enumeration value='1'/><xs:enumeration value='2'/></xs:restriction>|1|3")
        w = Split(Replace(v, "a|b", "a#b"), "|")
        Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
        Set m = wb.XmlMaps.Add(Sch("<xs:element name=""r""><xs:simpleType>" & Replace(w(0), "a#b", "a|b") & "</xs:simpleType></xs:element>"))
        ws.Range("A1").XPath.SetValue m, "/r"
        o = Replace(Mid(w(0), InStr(w(0), "base")), "xs:", "")
        For r = 1 To UBound(w)
            ws.Range("A1").NumberFormat = "General"
            If Left(w(r), 1) = "'" Then ws.Range("A1").Value = w(r) Else ws.Range("A1").Formula = "=" & Replace(w(r), "=", "")
            t1 = ""
            o = o & " | " & w(r) & " " & m.ExportXml(t1)
            If Err.Number <> 0 Then o = o & " E" & Err.Number: Err.Clear
        Next
        T o
        wb.Close False
    Next
    Fits_Own_Types = Done
End Function

' Order and number of elements as the schema asks for them.
Function Fits_Order_And_Number() As String
    Dim list As String
    list = Sch(Cx("r", El("s", "int", "maxOccurs=""3""") & El("t", "int", "minOccurs=""2"" maxOccurs=""2""")))
    Vals "three of three", list, "A1:A4 /r/s|1|2|3", "C1:C3 /r/t|1|2"
    Vals "four of three", list, "A1:A5 /r/s|1|2|3|4", "C1:C3 /r/t|1|2"
    Vals "one of two", list, "A1:A4 /r/s|1|2|3", "C1:C2 /r/t|1"
    Vals "none of the second", list, "A1:A4 /r/s|1|2|3"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:sequence>" & El("s", "int") & "<xs:sequence minOccurs=""0"">" & El("t", "int") & El("u", "int", Opt) & "</xs:sequence>" & El("v", "int", Opt) & "</xs:sequence></xs:complexType></xs:element>")
    Vals "inner sequence whole", list, "A1 /r/s|1", "A2 /r/t|2", "A3 /r/u|3", "A4 /r/v|4"
    Vals "inner sequence without", list, "A1 /r/s|1", "A4 /r/v|4"
    Vals "inner sequence in part", list, "A1 /r/s|1", "A3 /r/u|3"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:all>" & El("s", "int") & El("t", "int", Opt) & El("u", "int") & "</xs:all></xs:complexType></xs:element>")
    Vals "all of all", list, "A1 /r/u|1", "A2 /r/s|2"
    Vals "not all of all", list, "A1 /r/u|1", "A2 /r/t|2"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:sequence>" & El("s", "int", Opt) & "<xs:choice " & Opt & ">" & El("t", "int") & El("u", "int") & "</xs:choice></xs:sequence></xs:complexType></xs:element>")
    Vals "beside an optional choice", list, "A1 /r/s|1"
    list = Sch("<xs:element name=""r""><xs:complexType><xs:sequence>" & El("s", "int", Many) & "<xs:any namespace=""##other"" minOccurs=""0"" maxOccurs=""unbounded"" processContents=""lax""/></xs:sequence></xs:complexType></xs:element>")
    Vals "before anything", list, "A1:A3 /r/s|1|2"
    Fits_Order_And_Number = Done
End Function

' Leaves that repeat, with empty rows among them; attributes and texts with signs that are written in another way; more than one map.
Function Odd_Things() As String
    Dim list As String, wb As Workbook, ws As Worksheet, m As Object, m2 As Object, c, t1 As String
    On Error Resume Next
    list = Sch(Cx("r", El("s", "int", Many)))
    Vals "leaves", list, "A1:A5 /r/s|1||3"
    Vals "leaves that may be missing", Sch(Cx("r", El("s", "int", Many & Opt))), "A1:A5 /r/s|1||3"
    Vals "leaves that may be nil", Sch(Cx("r", El("s", "int", Many & Nil))), "A1:A5 /r/s|1||3"
    Vals "leaves that may be missing or nil", Sch(Cx("r", El("s", "int", Many & Opt & Nil))), "A1:A5 /r/s|1||3"
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set m = wb.XmlMaps.Add(Sch(Cx("r", El("s", "string"), "", "<xs:attribute name=""a"" type=""xs:string""/>")))
    ws.Range("A1").XPath.SetValue m, "/r/s"
    ws.Range("A2").XPath.SetValue m, "/r/@a"
    For Each c In Array("a" & vbLf & "b", "a" & vbTab & "b", "a>b<c&d""e'f", " a ", "a" & vbCrLf & "b", "a" & vbCr & "b", "a" & Chr(1) & "b", "a" & ChrW(&HFFFE) & "b", "]]>", ChrW(160), vbLf, " ")
        ws.Range("A1:A2").Value = c
        X "signs", m
    Next
    wb.Close False
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set m = wb.XmlMaps.Add("<xs:schema xmlns:xs=""http://www.w3.org/2001/XMLSchema"" targetNamespace=""urn:a"">" & Cx("r", El("s", "int")) & "</xs:schema>")
    Set m2 = wb.XmlMaps.Add("<xs:schema xmlns:xs=""http://www.w3.org/2001/XMLSchema"" targetNamespace=""urn:b"">" & Cx("q", El("s", "int")) & "</xs:schema>")
    ws.Range("A1").XPath.SetValue m, "/ns1:r/s"
    ws.Range("A2").XPath.SetValue m2, "/ns2:q/s"
    ws.Range("A1:A2").Value = 5
    X "first map", m
    X "second map", m2
    T m.RootElementNamespace.Prefix & " " & m2.RootElementNamespace.Prefix & " " & wb.XmlNamespaces.Value
    wb.Close False
    Odd_Things = Done
End Function

' What a sheet tells of a table that gets another size.
Function Sizes_Of_Tables() As String
    Dim wb As Workbook, ws As Worksheet, l As Listener, lo As ListObject, a
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set l = New Listener
    Set l.b = wb
    ws.Range("A3").Value = "one": ws.Range("A4").Value = 1
    T "table": Set lo = ws.ListObjects.Add(1, ws.Range("A3:A4"), , 1)
    For Each a In Array("A3:A6", "A3:C6", "A3:C6", "A3:B5", "A3:D8", "B3:C8", "A4:B8", "A3:B3")
        lo.Resize ws.Range(a): Told CStr(a)
    Next
    ws.Range("F3").Value = "there"
    lo.Resize ws.Range("B3:F5"): Told "B3:F5"
    T "without headers": lo.ShowHeaders = False
    T "with headers": lo.ShowHeaders = True
    T "totals": lo.ShowTotals = True
    T "without totals": lo.ShowTotals = False
    T "a row": lo.ListRows.Add: T "a column": lo.ListColumns.Add
    T "a row less": lo.ListRows(1).Delete: T "a column less": lo.ListColumns(1).Delete
    T "no table": lo.Unlist
    wb.Close False
    Sizes_Of_Tables = Done
End Function

' What cannot be bound, and what is said of it.
Function Bindings_Refused() As String
    Dim wb As Workbook, ws As Worksheet, m As Object, v, w, r
    On Error Resume Next
    For Each v In Array("<xs:element name=""r""><xs:complexType mixed=""true""><xs:sequence>" & El("s", "int") & "</xs:sequence></xs:complexType></xs:element>|/r", _
        Cx("r", Cx("x", El("y", "int")) & El("s", "int")) & "|/r|/r/x|/r/q|/q|r/s|/r/s/|//s|/r/@s|/r/n:s||/r/s|/r/s", "<xs:element name=""r""><xs:complexType/></xs:element>|/r", _
        "<xs:element name=""r""><xs:complexType><xs:attribute name=""a"" type=""xs:int""/></xs:complexType></xs:element>|/r|/r/@a", "<xs:element name=""r""/>|/r", "<xs:element name=""r"" type=""xs:anyType""/>|/r")
        w = Split(v, "|")
        Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
        Set m = wb.XmlMaps.Add(Sch(CStr(w(0))))
        Told "map"
        For r = 1 To UBound(w)
            ws.Cells(r, 1).XPath.SetValue m, CStr(w(r))
            Told CStr(w(r))
        Next
        wb.Close False
    Next
    Bindings_Refused = Done
End Function

' The schemas Excel makes of documents without one.
Function Schemas_Of_Documents() As String
    Dim wb As Workbook, m As Object, i, d
    On Error Resume Next
    For Each d In Array("<r>1</r>", "<r a=""1""/>", "<r a=""1"">x</r>", "<r><s>1</s><s>2</s></r>", "<r><s a=""1"">1</s><s>2.5</s></r>", _
        "<r><s><t>1</t></s><s><t>2</t><t>3</t></s></r>", "<r><x/><y/><x/></r>", "<r xmlns=""urn:a""><s>1</s></r>", "<r xmlns:p=""urn:p"" p:a=""1""><s/></r>", _
        "<p:r xmlns:p=""urn:p"" p:a=""1""><s p:b=""2"" c=""3""/><p:s>1</p:s></p:r>", "<r xmlns=""urn:a"" xmlns:b=""urn:b""><a>1</a><b:x k=""1""><b:y>2</b:y></b:x><b:x b:k=""1""><b:y>2</b:y></b:x></r>", _
        "<r>text<s>1</s>more</r>", "<r><!--c--><s>2026-01-31</s><t>true</t></r>")
        Set wb = Workbooks.Add
        Set m = wb.XmlMaps.Add(d)
        T CStr(d)
        For i = 1 To m.Schemas.Count
            T "  " & m.Schemas(i).Namespace.Uri & "|" & m.Schemas(i).Namespace.Prefix & "|" & m.RootElementNamespace.Prefix & "|" & m.Schemas(i).XML
        Next
        wb.Close False
    Next
    Schemas_Of_Documents = Done
End Function

Private Function Bytes_Of(path As String) As String
    Dim b() As Byte, f, i, t
    f = FreeFile
    Open path For Binary Access Read As #f
    ReDim b(LOF(f) - 1)
    Get #f, , b
    Close #f
    For i = 0 To 59
        If i <= UBound(b) Then t = t & IIf(b(i) >= 32 And b(i) < 127, Chr(b(i)), "[" & Hex(b(i)) & "]")
    Next
    t = t & " ... "
    For i = UBound(b) - 40 To UBound(b)
        If i >= 0 Then t = t & IIf(b(i) >= 32 And b(i) < 127, Chr(b(i)), "[" & Hex(b(i)) & "]")
    Next
    Bytes_Of = UBound(b) + 1 & " " & t
End Function

Private Sub Told(what As String, Optional v As Variant)
    If Err.Number <> 0 Then
        T what & " E" & Err.Number
    ElseIf IsMissing(v) Then
        T what & " ok"
    Else
        T what & " " & TypeName(v) & " " & CStr(v)
    End If
    Err.Clear
End Sub

Function Files_Of_It() As String
    Dim wb As Workbook, ws As Worksheet, m As Object, n As Object, p As String, v, t1 As String
    On Error Resume Next
    p = Environ$("TEMP") & "\freeslate-xml-"
    Kill p & "*": Err.Clear
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set m = wb.XmlMaps.Add(Sch(Cx("r", El("s", "string") & Cx("x", El("y", "int"), "maxOccurs=""unbounded"""))))
    Set n = wb.XmlMaps.Add(Sch(Cx("q", El("s", "string"))))
    ws.Range("A1").XPath.SetValue m, "/r/s"
    ws.Range("A1").Value = "Gr" & ChrW(252) & ChrW(223) & "e " & ChrW(8364) & ChrW(&HD83D) & ChrW(&HDE00)
    v = m.Export(p & "one.xml"): Told "export", v
    T Bytes_Of(p & "one.xml")
    v = Empty: v = m.Export(p & "one.xml"): Told "export again", v
    v = Empty: v = m.Export(p & "one.xml", False): Told "export again, not over", v
    v = Empty: v = m.Export(p & "one.xml", True): Told "export again, over", v
    v = Empty: v = m.Export(Environ$("TEMP") & "\freeslate-none\one.xml"): Told "no folder", v
    v = Empty: v = m.Export(p & "noending"): Told "no ending", v
    T Dir(p & "noending*")
    v = Empty: v = m.Export(""): Told "no name", v
    v = Empty: v = n.Export(p & "two.xml"): Told "not exportable", v
    wb.SaveAsXMLData p & "three.xml", m: Told "save as data"
    T Bytes_Of(p & "three.xml")
    T CStr(wb.Path = "")
    wb.SaveAsXMLData p & "three.xml", m: Told "save as data again"
    wb.SaveAsXMLData p & "four.xml", n: Told "save as data, not exportable"
    wb.SaveAsXMLData Environ$("TEMP") & "\freeslate-none\four.xml", m: Told "save as data, no folder"
    wb.SaveAsXMLData p & "five", m: Told "save as data, no ending"
    T Dir(p & "five*")
    wb.SaveAs p & "six.xml", 47: Told "save as 47"
    T Dir(p & "six*")
    ws.Range("A1").XPath.Clear
    t1 = "kept"
    v = Empty: v = m.ExportXml(t1): Told "nothing bound", v
    T t1
    ' an attribute that is not there, an error, a text of nothing
    Vals "attributes", Sch(Cx("r", El("s", "int"), "", "<xs:attribute name=""a"" type=""xs:int""/><xs:attribute name=""b"" type=""xs:int"" use=""required""/>")), "A1 /r/@a|=1/0", "A2 /r/@b|=1/0", "A3 /r/s|1"
    Vals "attributes empty", Sch(Cx("r", El("s", "int"), "", "<xs:attribute name=""a"" type=""xs:int""/><xs:attribute name=""b"" type=""xs:int"" use=""required""/>")), "A1 /r/@a", "A2 /r/@b", "A3 /r/s|1"
    Vals "attributes of nothing", Sch(Cx("r", El("s", "int"), "", "<xs:attribute name=""a"" type=""xs:int""/><xs:attribute name=""b"" type=""xs:int"" use=""required""/>")), "A1 /r/@a|=""""", "A2 /r/@b|=""""", "A3 /r/s|1"
    Vals "nil with attributes", Sch("<xs:element name=""r""><xs:complexType><xs:sequence><xs:element name=""x"" maxOccurs=""unbounded"" nillable=""true""><xs:complexType><xs:simpleContent><xs:extension base=""xs:int""><xs:attribute name=""a"" type=""xs:int""/></xs:extension></xs:simpleContent></xs:complexType></xs:element></xs:sequence></xs:complexType></xs:element>"), "A1:B4 /r/x /r/x/@a|1|2||3||"
    Vals "attribute alone of a nil", Sch("<xs:element name=""r""><xs:complexType><xs:sequence><xs:element name=""x"" maxOccurs=""unbounded"" nillable=""true""><xs:complexType><xs:simpleContent><xs:extension base=""xs:int""><xs:attribute name=""a"" type=""xs:int""/></xs:extension></xs:simpleContent></xs:complexType></xs:element></xs:sequence></xs:complexType></xs:element>"), "A1:A3 /r/x/@a|1"
    wb.Close False
    Kill p & "*": Err.Clear
    Files_Of_It = Done
End Function

' What the workbook and the application are told of exports and imports, and what comes of refusing them.
Function Events_Of_It() As String
    Dim wb As Workbook, ws As Worksheet, m As Object, l As Listener, p As String, t1 As String, f, r
    On Error Resume Next
    p = Environ$("TEMP") & "\freeslate-events.xml"
    Kill p: Err.Clear
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set l = New Listener
    Set l.b = wb: Set l.a = Application
    Set m = wb.XmlMaps.Add(Sch(Cx("r", El("s", "int") & Cx("x", El("y", "int") & El("z", "int"), Many) & Cx("w", El("v", "int"), Many))))
    m.Name = "map"
    ws.Range("A1").XPath.SetValue m, "/r/s"
    T "a column": ws.Range("A3").XPath.SetValue m, "/r/x/y", , True
    T "wider": ws.ListObjects(1).Resize ws.Range("A3:B4")
    T "its second column": ws.ListObjects(1).ListColumns(2).XPath.SetValue m, "/r/x/z"
    T "a column apart": ws.Range("D3").XPath.SetValue m, "/r/w/v", , True
    r = Empty: r = m.Export(Environ$("TEMP") & "\freeslate-none\x.xml"): Told "Export to no folder", r
    For Each f In Array(False, True)
        l.Refuses = f
        T "refuses " & CLng(f)
        t1 = "kept"
        r = Empty: r = m.ExportXml(t1): Told "ExportXml of nothing", r: T Flat(t1)
        r = Empty: r = m.ImportXml("<r><s>1</s><x><y>2</y><z>5</z></x><x><y>3</y><z>6</z></x><w><v>7</v></w></r>"): Told "ImportXml", r
        T Show(ws.Range("A1").Value) & " " & Show(ws.Range("A4").Value)
        t1 = "kept"
        r = Empty: r = m.ExportXml(t1): Told "ExportXml", r: T Flat(t1)
        r = Empty: r = m.Export(p, True): Told "Export", r: T "  " & Dir(p)
        r = Empty: r = m.Export(p): Told "Export over a file", r
        wb.SaveAsXMLData p, m: Told "SaveAsXMLData"
        r = Empty: r = m.Import(p): Told "Import", r
        r = Empty: r = m.ImportXml("<r><s>x</s></r>", True): Told "ImportXml that does not fit", r
        r = Empty: r = wb.XmlImportXml("<r><s>4</s></r>", m, True): Told "XmlImportXml", r
        r = Empty: r = wb.XmlImport(p, m, True): Told "XmlImport", r
        r = Empty: r = m.ImportXml("<r"): Told "ImportXml of no XML", r
        m.DataBinding.Refresh: Told "Refresh"
    Next
    T "nothing bound": ws.Range("D3").XPath.Clear: ws.Range("A1").XPath.SetValue m, "/r/w/v", , False: Told "bound once more"
    ws.ListObjects(1).ListColumns(1).XPath.Clear: ws.ListObjects(1).ListColumns(1).XPath.SetValue m, "/r/s": Told "a single one in a table"
    t1 = "kept": r = Empty: r = m.ExportXml(t1): Told "ExportXml of what cannot be", r: T Flat(t1)
    l.Refuses = False
    wb.XmlImportXml "<n><o>1</o></n>", Nothing, , ws.Range("F1"): Told "XmlImportXml of a new map"
    T wb.XmlMaps.Count & " " & Show(ws.Range("F1").Value)
    l.Refuses = True
    wb.XmlImportXml "<k><o>1</o><o>2</o></k>", Nothing, , ws.Range("H1"): Told "refused"
    T wb.XmlMaps.Count & " " & Show(ws.Range("H1").Value) & " " & ws.ListObjects.Count
    r = Empty: r = wb.XmlImport(p & "x", m): Told "no such file", r
    wb.Close False
    Kill p: Err.Clear
    Events_Of_It = Done
End Function
