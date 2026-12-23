' Names: made, changed, found, deleted.
'== Module1
Option Explicit

Private Sub Begin()
    Dim i As Long
    Application.Goto Sheet1.Range("B2")
    For i = ThisWorkbook.Names.Count To 1 Step -1
        ThisWorkbook.Names(i).Delete
    Next
End Sub

Public Function Made() As String
    Dim r As Variant
    On Error Resume Next
    Dim n As Name
    Begin
    P Names.Count
    Set n = ThisWorkbook.Names.Add("Total", "=Sheet1!$A$1:$B$2")
    P TypeName(n) & n.Name & n.RefersTo & n.Value & n.Index
    P n.RefersToRange.Address
    P n.RefersToR1C1
    P n.RefersToLocal
    P n.RefersToR1C1Local
    P n.NameLocal
    P n.Visible
    P n.Comment
    P n.MacroType
    r = Empty: r = n.ShortcutKey: P r
    r = Empty: r = n.Category: P r
    P n.Parent Is ThisWorkbook
    P n.ValidWorkbookParameter & n.WorkbookParameter
    P Names("total").Name
    P Names.Item("TOTAL").Name
    P Names(1).Name
    r = Empty: r = Names("nothing").Name: P r
    r = Empty: r = Names(2).Name: P r
    r = Empty: r = Names(0).Name: P r
    P Range("Total").Address
    P Names.Count
    Made = Done()
End Function

Public Function MadeOtherwise() As String
    On Error Resume Next
    Dim n As Name
    Begin
    Set n = Names.Add(Name:="a_1", RefersToR1C1:="=R1C1")
    P n.RefersTo
    Set n = Names.Add("rel", "=A1")
    P n.RefersTo & " " & n.RefersToR1C1
    Set n = Names.Add("rel2", "=Sheet1!B3")
    P n.RefersToR1C1
    Set n = Names.Add("number", 5)
    P n.RefersTo & TypeName(n.RefersTo)
    Set n = Names.Add("text", "abc")
    P n.RefersTo
    Set n = Names.Add("formula", "=SUM(Sheet1!$A$1:$A$3)*2")
    P n.RefersTo
    P n.RefersToLocal
    Set n = Names.Add("local", RefersToLocal:="=SUMME(Sheet1!$A$1;1,5)")
    P n.RefersTo
    Set n = Names.Add("rng", Sheet1.Range("C3:D4"))
    P n.RefersTo
    Set n = Names.Add("list", Array(1, 2, 3))
    P n.RefersTo
    Set n = Names.Add("hidden", "=1", False)
    P n.Visible
    Set n = Names.Add("bool", True)
    P n.RefersTo
    Set n = Names.Add("empty", "")
    P n.RefersTo
    Set n = Names.Add("date", DateSerial(2020, 1, 2))
    P n.RefersTo
    Set n = Nothing
    Set n = Names.Add("nothing")
    P n Is Nothing
    Set n = Names.Add("bad", "=SUM(")
    P n Is Nothing
    P Names.Count
    Begin
    MadeOtherwise = Done()
End Function

Public Function NamesRefused() As String
    On Error Resume Next
    Begin
    Names.Add "A1", "=1": P 0
    Names.Add "R1C1", "=1": P 0
    Names.Add "R", "=1": P 0
    Names.Add "C", "=1": P 0
    Names.Add "1a", "=1": P 0
    Names.Add "a b", "=1": P 0
    Names.Add "a-b", "=1": P 0
    Names.Add "a.b", "=1": P 0
    Names.Add "_a", "=1": P 0
    Names.Add "\a", "=1": P 0
    Names.Add "a?b", "=1": P 0
    Names.Add "", "=1": P 0
    Names.Add String(255, "x"), "=1": P 0
    Names.Add String(256, "x"), "=1": P 0
    Names.Add "XFD1", "=1": P 0
    Names.Add "XFE1", "=1": P 0
    Names.Add "TRUE", "=1": P 0
    Names.Add "WAHR", "=1": P 0
    Names.Add "Z1S1", "=1": P 0
    Names.Add "RC", "=1": P 0
    Names.Add "SUM", "=1": P 0
    Names.Add "ä", "=1": P 0
    P Names.Count
    Begin
    NamesRefused = Done()
End Function

Public Function OfSheets() As String
    On Error Resume Next
    Dim n As Name, w As Worksheet
    Begin
    Set w = Worksheets.Add(After:=Sheet1)
    w.Name = "Other"
    Sheet1.Activate
    Set n = Sheet1.Names.Add("place", "=Sheet1!$A$1")
    P n.Name & TypeName(n.Parent) & n.Parent.Name
    Set n = w.Names.Add("place", "=Other!$B$2")
    P n.Name
    Set n = Names.Add("place", "=Sheet1!$C$3")
    P n.Name
    P Names.Count & Sheet1.Names.Count & w.Names.Count
    P Range("place").Address & w.Range("place").Address
    Set n = Names.Add("Other!second", "=5")
    P n.Name & w.Names.Count
    P Names("place").RefersTo
    P Names("Other!place").RefersTo
    P w.Names("place").RefersTo
    P w.Names("Other!place").RefersTo
    P Names(1).Name & " " & Names(2).Name & " " & Names(3).Name & " " & Names(4).Name
    w.Name = "My other"
    P Names("'My other'!place").Name
    P Names("'My other'!place").RefersTo
    w.Delete
    P Names.Count
    Begin
    OfSheets = Done()
End Function

Public Function Changed() As String
    Dim r As Variant
    On Error Resume Next
    Dim n As Name
    Begin
    Set n = Names.Add("first", "=Sheet1!$A$1")
    Range("C1").Formula = "=first*2"
    Range("A1").Value = 4
    n.Name = "second": P 0
    P n.Name & Names.Count
    P Range("C1").Formula & Range("C1").Value
    n.RefersTo = "=Sheet1!$A$2": P 0
    P n.RefersTo & Range("C1").Value
    n.RefersTo = "=SUM(": P 0
    P n.RefersTo
    n.Value = "=7": P 0
    P n.RefersTo & Range("C1").Value
    n.RefersToR1C1 = "=R3C3": P 0
    P n.RefersTo
    n.Comment = "about": P 0
    P n.Comment
    n.Visible = False: P 0
    P n.Visible
    n.Name = "A1": P 0
    P n.Name
    n.Delete: P 0
    P Names.Count
    r = Empty: r = n.Name: P r
    P Range("C1").Formula & Show(Range("C1").Value)
    r = Empty: r = Names("second").Name: P r
    Sheet1.Cells.Clear
    Changed = Done()
End Function

Public Function SortedNames() As String
    On Error Resume Next
    Dim n As Name, s As String
    Begin
    Names.Add "beta", "=1"
    Names.Add "Alpha", "=1"
    Names.Add "_x", "=1"
    Names.Add "alpha2", "=1"
    Names.Add "alpha10", "=1"
    Names.Add "Zeta", "=1"
    Names.Add "ähnlich", "=1"
    Names.Add "a.b", "=1"
    Names.Add "ab", "=1"
    Names.Add "a_b", "=1"
    For Each n In Names
        s = s & n.Name & ","
    Next
    P s
    P Names("beta").Index
    Begin
    SortedNames = Done()
End Function

Public Function RangeOfNames() As String
    Dim r As Variant
    On Error Resume Next
    Dim n As Name
    Begin
    Sheet1.Range("B2:C3").Name = "block"
    P Names("block").RefersTo
    P Sheet1.Range("B2:C3").Name.Name
    r = Empty: r = Sheet1.Range("B2").Name.Name: P r
    P Sheet1.Range("block").Address
    P Range("block").Cells(1, 1).Address
    Set n = Names.Add("constant", "=5")
    r = Empty: r = n.RefersToRange.Address: P r
    r = Empty: r = Range("constant").Address: P r
    P Evaluate("constant")
    P [block].Address
    Sheet1.Range("B2").Value = 3
    P Evaluate("SUM(block)")
    Sheet1.Rows(1).Insert
    P Names("block").RefersTo
    Sheet1.Rows("3:4").Delete
    P Names("block").RefersTo
    r = Empty: r = Names("block").RefersToRange.Address: P r
    Begin
    Sheet1.Cells.Clear
    RangeOfNames = Done()
End Function

Public Function CreatedFromLabels() As String
    On Error Resume Next
    Begin
    Range("A1").Value = "One"
    Range("B1").Value = "Two"
    Range("A2").Value = 1
    Range("B2").Value = 2
    Range("A1:B2").CreateNames Top:=True: P 0
    P Names.Count & Names(1).Name & Names(1).RefersTo & Names(2).RefersTo
    Begin
    Sheet1.Cells.Clear
    CreatedFromLabels = Done()
End Function
