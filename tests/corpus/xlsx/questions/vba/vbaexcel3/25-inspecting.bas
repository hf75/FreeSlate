' What a workbook is looked through for and freed of, signature lines, histories of shared workbooks that are merged and shortened, XML documents that are opened.
Option Explicit

Private Function Own(f As String) As String
    Own = ThisWorkbook.Path & "\" & f
End Function

Private Function Held(s As Worksheet) As String
    Dim c As Range
    For Each c In s.UsedRange
        If Not IsEmpty(c.Value) Then Held = Held & c.Address(0, 0) & "=" & c.Formula & " "
    Next
End Function

Private Sub Look(b As Workbook, i As Long, what As String)
    Dim status As Long, results As String
    On Error Resume Next
    status = -9
    If what = "Fix" Then b.DocumentInspectors(i).Fix status, results Else b.DocumentInspectors(i).Inspect status, results
    T i & " " & what & " " & status & " " & (Len(results) > 0) & " E" & Err.Number
End Sub

Public Function Inspected() As String
    Dim b As Workbook, s As Worksheet, i As Long
    Set b = Workbooks.Add
    Set s = b.Worksheets(1)
    Ps TypeName(b.DocumentInspectors), b.DocumentInspectors.Count, TypeName(b.DocumentInspectors.Parent), TypeName(b.DocumentInspectors(1).Parent)
    For i = 1 To 5
        Look b, i, "clean"
    Next
    s.Rows(3).Hidden = True: s.Columns(4).Hidden = True: s.Range("A3").Value = 5: s.Range("D1").Value = 7
    b.Worksheets.Add.Name = "Gone": s.Range("A1").Value = 1: b.Worksheets("Gone").Range("A1").Value = 3: b.Worksheets("Gone").Visible = False
    s.PageSetup.CenterHeader = "Top": s.PageSetup.LeftFooter = "Foot"
    s.Shapes.AddShape(1, 10, 10, 20, 20).Visible = False
    b.CustomXMLParts.Add "<a xmlns='urn:x'>1</a>"
    For i = 1 To 5
        Look b, i, "full": Look b, i, "Fix": Look b, i, "after"
    Next
    T Held(s)
    Ps b.Worksheets.Count, s.PageSetup.CenterHeader, s.PageSetup.LeftFooter, s.Shapes.Count, b.CustomXMLParts.Count
    On Error Resume Next
    P b.DocumentInspectors(9).Name: Er
    P b.DocumentInspectors(0).Name: Er
    P b.DocumentInspectors("x").Name: Er
    b.Close False
    Inspected = Done
End Function

Public Function Signed() As String
    Dim b As Workbook, x As Object, y As Object, i As Long
    Set b = Workbooks.Add
    Set x = b.Signatures
    Q x, "Count", "Subset", "CanAddSignatureLine"
    P TypeName(x.Parent)
    On Error Resume Next
    x.Subset = 9: P x.Subset: Er
    P TypeName(x.Item(1)): Er
    Set y = x.AddSignatureLine()
    Q y, "IsSigned", "IsSignatureLine", "CanSetup", "SortHint", "IsValid", "Signer", "Issuer", "SignDate", "ExpireDate", "IsCertificateExpired", "IsCertificateRevoked", "AttachCertificate"
    P TypeName(y.Parent)
    Ps TypeName(y.SignatureLineShape), y.SignatureLineShape.Type
    Q y.Setup, "ReadOnly", "SignatureProvider", "SuggestedSignerLine2", "SuggestedSignerEmail", "AllowComments", "ShowSignDate", "AdditionalXml"
    y.Setup.SuggestedSigner = "Ada": y.Setup.SuggestedSignerLine2 = "Boss": y.Setup.SuggestedSignerEmail = "a@b.c": y.Setup.SigningInstructions = "Please"
    y.Setup.AllowComments = True: y.Setup.ShowSignDate = False
    Q y.Setup, "SuggestedSigner", "SuggestedSignerLine2", "SuggestedSignerEmail", "SigningInstructions", "AllowComments", "ShowSignDate"
    For i = 0 To 5
        x.Subset = i: Ps i, x.Count
    Next
    x.Subset = 5: P x.Item(1).Setup.SuggestedSigner: Er
    y.Delete: Er
    Ps x.Count, b.Worksheets(1).Shapes.Count
    b.Close False
    Signed = Done
End Function

Public Function Merged() As String
    Dim b As Workbook, c As Workbook, f
    On Error Resume Next
    Set b = Workbooks.Add
    b.Worksheets(1).Range("A1:A5").Value = 1: b.Worksheets(1).Range("B1").Formula = "=SUM(A1:A5)": b.Worksheets(1).Range("C1:C5").Value = "x"
    b.MergeWorkbook Own("none.xlsx"): Er
    b.SaveAs Own("merge1.xlsx"), 51, AccessMode:=2
    Ps b.MultiUserEditing, Err.Number
    b.SaveCopyAs Own("merge2.xlsx")
    Set c = Workbooks.Open(Own("merge2.xlsx"))
    With c.Worksheets(1)
        .Range("A1").Value = 20: .Range("A2").Value = 21: .Range("D4").Formula = "=A4*2": .Rows(3).Insert: .Range("C3").Value = "new": .Range("C6").ClearContents
    End With
    c.Worksheets.Add.Range("A1").Value = "on a new sheet"
    c.Save: Er
    c.Close False
    b.Worksheets(1).Range("A1").Value = 10: b.Worksheets(1).Range("A4").Value = 13: b.Worksheets(1).Rows(1).Insert: b.Worksheets(1).Range("E9").Value = "own"
    T Held(b.Worksheets(1))
    b.MergeWorkbook Own("merge2.xlsx"): Er
    Ps b.Worksheets.Count, b.Saved, b.Name, b.MultiUserEditing
    T Held(b.Worksheets(b.Worksheets.Count))
    T Held(b.Worksheets(1))
    b.Save: Er
    b.MergeWorkbook Own("merge2.xlsx"): Er
    T Held(b.Worksheets(b.Worksheets.Count))
    Set c = Workbooks.Add: c.SaveAs Own("other.xlsx"), 51: c.Close False
    Set c = Workbooks.Add: c.SaveAs Own("foreign.xlsx"), 51, AccessMode:=2: c.Close False
    For Each f In Array("other.xlsx", "foreign.xlsx", "none.xlsx")
        b.MergeWorkbook Own(CStr(f)): Er: T CStr(f)
    Next
    b.Close False
    Merged = Done
End Function

Public Function Purged() As String
    Dim b As Workbook, d
    On Error Resume Next
    Set b = Workbooks.Add
    b.PurgeChangeHistoryNow 1: Er
    b.SaveAs Own("shared.xlsx"), 51, AccessMode:=2
    b.Worksheets(1).Range("A1").Value = 2: b.Save
    For Each d In Array(0, 1, 40000)
        b.PurgeChangeHistoryNow d: Er: T "days " & d
    Next
    b.PurgeChangeHistoryNow 1, "x": Er
    P b.ChangeHistoryDuration
    b.Close False
    Purged = Done
End Function

Private Sub Told(b As Workbook)
    Ps b.Name, b.Worksheets.Count, b.Saved, b.ReadOnly, b.FileFormat, b.Worksheets(1).ListObjects.Count, b.XmlMaps.Count
    T Held(b.Worksheets(1))
    b.Close False
End Sub

Public Function Loaded() As String
    Dim i
    On Error Resume Next
    Open Own("orders.xml") For Output As #1
    Print #1, "<orders shop=""North""><order id=""1""><who>Ada</who><item n=""2"">Tea</item><item n=""3"">Cup</item></order><order id=""2""><who>Bob</who><item n=""1"">Pot</item></order></orders>"
    Close #1
    Told Workbooks.Open(Own("orders.xml"))
    Told Workbooks.OpenXML(Own("orders.xml"))
    Told Workbooks.OpenXML(Own("orders.xml"), , 1)
    For Each i In Array(2, 3)
        With Workbooks.OpenXML(Own("orders.xml"), , i)
            Ps .Worksheets.Count, .Saved, .ReadOnly, .FileFormat, .Path, .Worksheets(1).ListObjects.Count, .XmlMaps.Count, .XmlMaps(1).RootElementName
            T Held(.Worksheets(1))
            .Close False
        End With
    Next
    P Workbooks.OpenXML(Own("orders.xml"), , 9).Name: Er
    P Workbooks.OpenXML(Own("none.xml"), , 2).Name: Er
    ThisWorkbook.ReloadAs 1252: Er
    Loaded = Done
End Function
