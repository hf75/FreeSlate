' What Find and Replace remember of each other, what they make of an empty text, and where the cells in use end with notes beside them.
Option Explicit

Private Function H(r As Range) As String
    Dim c As Range
    For Each c In r.Cells
        H = H & TypeName(c.Value) & ":" & c.Text & "|"
    Next
End Function

Private Function Spot(r As Variant) As String
    If r Is Nothing Then Spot = "-" Else Spot = r.Address(0, 0)
End Function

Private Sub Apples(w As Worksheet)
    w.Range("A1").Value = "Apple": w.Range("A2").Value = "apple"
End Sub

Private Function Spread() As Worksheet
    Set Spread = Fresh()
    Spread.Range("A1").Value = 1: Spread.Range("A2").Value = "x": Spread.Range("A4").Value = 2: Spread.Range("C3").Value = 5
End Function

Function LetterCase() As String
    Dim w As Worksheet, r As Range
    On Error Resume Next
    Set w = Fresh()
    Apples w
    w.Range("A1:A2").Replace "zz", "y", xlPart, xlByRows, True
    w.Range("A1:A2").Replace "APPLE", "pear": T H(w.Range("A1:A2"))
    Apples w
    Set r = w.Range("A1:A2").Find("zz", MatchCase:=True)
    w.Range("A1:A2").Replace "APPLE", "pear": T H(w.Range("A1:A2"))
    Apples w
    w.Range("A1:A2").Replace "zz", "y", xlPart, xlByRows, False
    Set r = w.Range("A1:A2").Find("apple", w.Range("A2"), MatchCase:=True): T Spot(r)
    Set r = w.Range("A1:A2").FindNext(r): T Spot(r)
    Set r = w.Range("A1:A2").Find("APPLE"): T Spot(r)
    w.Range("A1:A2").Replace "APPLE", "pear": T H(w.Range("A1:A2"))
    LetterCase = Done()
End Function

Function Recorded() As String
    Dim w As Worksheet
    On Error Resume Next
    Set w = Spread()
    T Spot(w.Cells.Find(What:="x", After:=w.Range("A1"), LookIn:=xlFormulas2, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False, SearchFormat:=False))
    T Spot(w.Cells.Find(What:="5", After:=w.Range("A1"), LookIn:=-4185, LookAt:=xlWhole)): Note
    Recorded = Done()
End Function

Function Empties() As String
    Dim w As Worksheet, r As Range
    On Error Resume Next
    Set w = Fresh()
    T Spot(w.Cells.Find("", LookAt:=xlWhole)) & " " & Spot(w.Range("A1:A5").Find("", LookAt:=xlWhole)) & " " & Spot(w.Range("B2").Find(""))
    Set w = Spread()
    T Spot(w.Range("A1:A9").Find("", LookAt:=xlWhole)) & " " & Spot(w.Range("A1:A9").Find("", LookAt:=xlPart)) & " " & Spot(w.Range("A1:A9").Find("", LookIn:=xlValues, LookAt:=xlWhole))
    T Spot(w.Columns(1).Find("", LookAt:=xlWhole)) & " " & Spot(w.Columns("A").Find("", w.Range("A3"), LookAt:=xlWhole)) & " " & Spot(w.Columns("A").Find("", w.Range("A5"), LookAt:=xlWhole)) & " " & Spot(w.Columns("A").Find("", w.Range("A4"), LookAt:=xlWhole))
    T Spot(w.Columns("E").Find("", LookAt:=xlWhole)) & " " & Spot(w.Range("A8:A9").Find("", LookAt:=xlWhole)) & " " & Spot(w.Range("D1:E1").Find("", LookAt:=xlWhole))
    T Spot(w.Columns("A").Find("", LookAt:=xlWhole, SearchDirection:=xlPrevious)) & " " & Spot(w.Range("A1:C9").Find("", LookAt:=xlWhole, SearchDirection:=xlPrevious))
    T Spot(w.Cells.Find("", LookAt:=xlWhole, SearchOrder:=xlByRows)) & " " & Spot(w.Cells.Find("", LookAt:=xlWhole, SearchOrder:=xlByColumns))
    Set r = w.Range("A1:C4").Find("", LookAt:=xlWhole, SearchOrder:=xlByRows): T Spot(r)
    Set r = w.Range("A1:C4").FindNext(r): T Spot(r)
    w.Range("A3").Formula = "="""""
    T Spot(w.Range("A1:A4").Find("", LookIn:=xlValues, LookAt:=xlWhole)) & " " & Spot(w.Range("A1:A4").Find("", LookIn:=xlFormulas, LookAt:=xlWhole))
    T Spot(w.Range("A1:A9").Find("*", w.Range("A4"), LookIn:=xlValues))
    Empties = Done()
End Function

Function Fillings() As String
    Dim w As Worksheet
    On Error Resume Next
    Set w = Fresh()
    w.Range("A1:A2").Replace "", "new", xlWhole: T H(w.Range("A1:A3"))
    Set w = Fresh()
    w.Range("A1").Value = 1: w.Range("C3").Value = 3: w.Range("A1:D5").Replace "", "n", xlWhole: T H(w.Range("A1:D5")) & " " & w.UsedRange.Address(0, 0)
    Set w = Fresh()
    w.Range("A1").Value = "a": w.Range("C3").Value = 3: w.Range("A1:C3").Replace "", "n", xlPart: T H(w.Range("A1:C3"))
    Set w = Fresh()
    w.Range("A1").Value = "a": w.Range("C3").Value = 3: w.Range("A1:C3").Replace What:="", Replacement:=0, LookAt:=xlWhole: T H(w.Range("A1:C3"))
    Set w = Fresh()
    w.Range("A1").Formula = "=""""": w.Range("A1:A2").Replace "", "n", xlWhole: T H(w.Range("A1:A2"))
    Fillings = Done()
End Function

Function Noted() As String
    Dim w As Worksheet
    On Error Resume Next
    Set w = Fresh()
    w.Range("E5").AddComment "note"
    T w.UsedRange.Address(0, 0) & " " & w.Cells.SpecialCells(xlCellTypeLastCell).Address(0, 0)
    w.Range("A1").Value = 1
    T w.UsedRange.Address(0, 0) & " " & w.Cells.SpecialCells(xlCellTypeBlanks).Address(0, 0)
    Noted = Done()
End Function
