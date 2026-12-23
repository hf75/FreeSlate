' Functions of modules in formulas, in depth: errors in them, what they may do, their types, names that call them, other workbooks.
'== Module1
Option Explicit
Public calls As Long
Public seen As String

Public Function Raises(ByVal n As Long) As Double
    Err.Raise n
End Function

Public Function Natural(ByVal n As Long) As Variant
    Dim i As Integer, a(1 To 3) As Long, o As Object, r As Range, x As Double, s As String
    Select Case n
        Case 1: x = 0: Natural = 1 / x
        Case 2: x = 0: Natural = x / x
        Case 3: i = 32767: i = i + 1
        Case 4: s = "x": x = CDbl(s)
        Case 5: i = 5: a(i) = 1
        Case 6: x = o.Row
        Case 7: Set o = Range("A1"): x = o.Nowhere
        Case 8: x = Application.WorksheetFunction.VLookup("none", Range("A1:B2"), 2, False)
        Case 9: x = Sqr(-1)
        Case 10: x = Range("A1:B1").Value
        Case 11: x = Range("A9").Offset(-20, 0).Value
        Case 12: x = Worksheets("nowhere").Index
        Case 14: x = 1E+300: Natural = x * x
        Case 16: Natural = CVErr(xlErrDiv0)
        Case 17: Natural = CVErr(2000)
        Case 18: Natural = CVErr(2050)
        Case 19: Err.Raise vbObjectError + 5
        Case 20: Err.Raise xlErrNA
    End Select
End Function

Public Function Handled( ) As Double
    On Error GoTo Wrong
    Err.Raise 5000
    Exit Function
Wrong:
    Handled = Err.Number
End Function

Public Function Skipped( ) As Double
    On Error Resume Next
    Err.Raise 5000
    Skipped = 1
End Function

Public Function Outer(ByVal n As Long) As Double
    On Error Resume Next
    Outer = Raises(n)
    Outer = Err.Number
End Function

Public Function Twice(ByVal x As Double) As Double
    calls = calls + 1
    Twice = x * 2
End Function

' What a function may do and what not: each attempt by its number, the error behind it.
Public Function Tries(ByVal first As Long, ByVal last As Long) As String
    Dim i As Long, r As Range
    On Error Resume Next
    For i = first To last
        Err.Clear
        Select Case i
            Case 1: Range("H1").NumberFormat = "0.00"
            Case 2: Columns(8).ColumnWidth = 30
            Case 3: Range("H1").AddComment "x"
            Case 4: ActiveSheet.Shapes.AddShape 1, 10, 10, 50, 50
            Case 5: Range("A1").ClearContents
            Case 6: Range("H1").Formula = "=1"
            Case 7: Range("A1").Copy Range("H1")
            Case 8: Rows(9).Insert
            Case 9: Range("A1:A3").Sort Range("A1")
            Case 10: Application.Calculation = xlCalculationManual
            Case 11: Application.EnableEvents = False
            Case 12: Application.ScreenUpdating = False
            Case 13: ActiveWindow.Zoom = 50
            Case 14: ActiveWindow.DisplayGridlines = False
            Case 15: Sheets(1).Visible = False
            Case 16: ThisWorkbook.Names("own").Delete
            Case 17: ThisWorkbook.Names("own").RefersTo = "=2"
            Case 18: Range("B1").Activate
            Case 19: Application.Goto Range("B2")
            Case 20: Range("A1").Hyperlinks.Add Range("A1"), "", "A2"
            Case 21: Range("A1").Validation.Delete
            Case 22: ActiveSheet.Protect
            Case 23: Range("A1").Font.Bold = True
            Case 24: Range("A1").Value = Range("A1").Value
            Case 25: ThisWorkbook.CustomDocumentProperties.Add "made", False, 4, "x"
            Case 26: ThisWorkbook.Date1904 = True
            Case 27: ActiveSheet.PageSetup.CenterHeader = "x"
            Case 28: Application.Calculate
            Case 29: Range("A1").Calculate
            Case 30: ThisWorkbook.Saved = True
            Case 31: Range("A1:A3").AutoFilter 1, 5
            Case 32: ActiveSheet.ScrollArea = "A1:B5"
            Case 33: Application.Cursor = xlWait
            Case 34: Application.DisplayAlerts = False
            Case 35: Range("A1").Locked = False
            Case 36: Rows(1).Hidden = True
            Case 37: Range("H1:I1").Merge
            Case 38: Range("A1").Replace "1", "2"
            Case 39: ActiveSheet.Tab.Color = 255
            Case 40: Application.Iteration = True
            Case 41: Range("A1").Name = "made"
            Case 42: Application.Undo
            Case 43: ActiveSheet.Copy
            Case 44: Workbooks.Add
            Case 45: Application.CutCopyMode = False
            Case 46: Application.ReferenceStyle = xlR1C1
            Case 47: ThisWorkbook.PrecisionAsDisplayed = False
            Case 48: ActiveSheet.Calculate
            Case 49: ActiveSheet.EnableCalculation = True
            Case 50: Application.Volatile True
        End Select
        Tries = Tries & i & ":" & Err.Number & " "
    Next
    Err.Clear
End Function

' What a function can read.
Public Function Looks(ByVal n As Long) As Variant
    Dim r As Range, i As Long
    Select Case n
        Case 1: Set r = Range("A1:A3").Find("text"): Looks = r.Address
        Case 2: Looks = Range("A1").CurrentRegion.Address
        Case 3: Looks = Range("A1").End(xlDown).Address
        Case 4: Looks = ActiveSheet.UsedRange.Address
        Case 5: Looks = Range("A1:C5").SpecialCells(xlCellTypeConstants).Address
        Case 6: Looks = Application.WorksheetFunction.Sum(Range("A1:A2"))
        Case 7: Looks = Evaluate("A1*2")
        Case 8: Looks = Application.Evaluate("SUM(A1:A2)")
        Case 9: Looks = [A1]
        Case 10: Looks = Application.Caller.Offset(0, 1).Address
        Case 11: Looks = Application.Caller.Formula
        Case 12: Looks = Range("A3").Text
        Case 13: Looks = Range("A1").Interior.ColorIndex
        Case 14: Looks = Application.Run("Twice", 5)
        Case 15: Looks = Application.Caller.Value
        Case 16: Looks = TypeName(Selection)
        Case 17: Looks = Range("A1").HasFormula
        Case 18: Looks = Application.Count(Range("A1:A3"))
        Case 19: Looks = Application.Match("nowhere", Range("A1:A3"), 0)
        Case 20: Looks = Worksheets.Count
        Case 21: Looks = Evaluate("Twice(4)")
        Case 22: Looks = Application.Caller.Parent.Index
        Case 23: Looks = Application.ThisCell.Row
        Case 24: Looks = Range("own").Value
        Case 25: Looks = Range("A1:A3").Rows.Count
        Case 26: Looks = Range("A1").Precedents.Address
        Case 27: Looks = Application.International(xlCountryCode) > 0
        Case 28: Looks = Range("A1:A3").Cells(2).Value
    End Select
End Function

Private Function V(ByVal formula As String) As String
    Dim n As Long, s As String
    Err.Clear
    Range("D5").ClearContents
    On Error GoTo Wrong
    Range("D5").Formula = formula
    n = Err.Number
    Err.Clear
    V = Show(Range("D5").Value)
    If n <> 0 Then V = V & " E" & n
    Exit Function
Wrong:
    V = "raised " & Err.Number
End Function

Private Sub T(ByVal formula As String)
    Dim s As String
    s = V(formula)
    P formula & " " & s
End Sub

Private Function Got(ByVal cell As String) As String
    Err.Clear
    Got = Show(Range(cell).Value)
End Function

Private Sub Begin()
    Sheet1.Activate
    Sheet1.Cells.Clear
    Range("A1").Value = 100
    Range("A2").Value = 3
    Range("A3").Value = "text"
    Range("B1").Value = True
    ThisWorkbook.Names.Add "own", "=Sheet1!$A$2"
    Range("A5").Select
    calls = 0
    seen = ""
End Sub

Public Function ErrorsRaised() As String
    On Error Resume Next
    Dim i As Variant
    Begin
    For Each i In Array(3, 5, 6, 7, 9, 10, 11, 13, 16, 18, 28, 35, 52, 53, 70, 91, 94, 380, 424, 429, 438, 440, 448, 449, 450, 1000, 1004, 2007, 2015, 2042, 5000, 40040)
    T "=Raises(" & i & ")"
    Next
    ErrorsRaised = Done()
End Function

Public Function ErrorsMade() As String
    On Error Resume Next
    Begin
    T "=Natural(1)"
    T "=Natural(2)"
    T "=Natural(3)"
    T "=Natural(4)"
    T "=Natural(5)"
    ErrorsMade = Done()
End Function

Public Function ErrorsMade2() As String
    On Error Resume Next
    Begin
    T "=Natural(6)"
    T "=Natural(7)"
    T "=Natural(8)"
    ErrorsMade2 = Done()
End Function

Public Function ErrorsMade3() As String
    On Error Resume Next
    Begin
    T "=Natural(9)"
    T "=Natural(10)"
    T "=Natural(11)"
    ErrorsMade3 = Done()
End Function

Public Function ErrorsMade4() As String
    On Error Resume Next
    Begin
    T "=Natural(12)"
    T "=Natural(14)"
    ErrorsMade4 = Done()
End Function

Public Function ErrorsMade5() As String
    On Error Resume Next
    Begin
    T "=Natural(16)"
    T "=Natural(17)"
    ErrorsMade5 = Done()
End Function

Public Function ErrorsMade6() As String
    On Error Resume Next
    Begin
    T "=Natural(18)"
    ErrorsMade6 = Done()
End Function

Public Function ErrorsMade7() As String
    On Error Resume Next
    Begin
    T "=Natural(19)"
    ErrorsMade7 = Done()
End Function

Public Function ErrorsMade8() As String
    On Error Resume Next
    Begin
    T "=Natural(20)"
    ErrorsMade8 = Done()
End Function

Public Function ErrorsHandled() As String
    On Error Resume Next
    Begin
    T "=Handled()"
    T "=Skipped()"
    T "=Outer(5)"
    T "=Outer(11)"
    T "=IFERROR(Raises(5000),7)"
    T "=1+Raises(5000)"
    T "=ERROR.TYPE(Raises(5000))"
    T "=Twice(5)+Raises(5000)+Twice(6)"
    P calls
    ErrorsHandled = Done()
End Function

Public Function AfterErrors() As String
    On Error Resume Next
    Begin
    Range("D1").Formula = "=Raises(A1)"
    P Err.Number & " " & Err.Description & " " & Err.Source
    P Got("D1")
    Range("D2").Formula = "=IFERROR(D1,1)+A1"
    P Err.Number
    P Got("D2")
    Range("D3").Formula = "=Twice(A1)"
    P Err.Number
    P Got("D3")
    Range("A1").Value = 5000
    P Err.Number
    P Got("D1") & Got("D2") & Got("D3")
    Range("A2").Value = 5
    P Err.Number
    Application.CalculateFull
    P Err.Number
    Err.Clear
    Range("D1").Calculate
    P Err.Number
    Err.Clear
    Range("A1").Value = 11
    P Err.Number
    P Got("D1") & Got("D2") & Got("D3")
    Range("D1:D3").ClearContents
    AfterErrors = Done()
End Function

Public Function AfterErrorsKept() As String
    On Error Resume Next
    Begin
    On Error Resume Next
    Err.Raise 77
    Range("D1").Formula = "=Twice(A1)"
    P "after a good one"
    Err.Raise 77
    Range("D1").Formula = "=Raises(5000)"
    P "after a bad one"
    Err.Raise 77
    Range("D1").Formula = "=Handled()"
    P "after one handled"
    Range("D1").ClearContents
    AfterErrorsKept = Done()
End Function

Public Function TriedCells() As String
    On Error Resume Next
    Begin
    T "=Tries(1,9)"
    P Got("A1") & Got("H1") & Range("H1").NumberFormat & Range("H1").HasFormula
    TriedCells = Done()
End Function

Public Function TriedSettings() As String
    On Error Resume Next
    Begin
    T "=Tries(10,14)"
    P Application.Calculation & Application.EnableEvents & Application.ScreenUpdating
    P ActiveWindow.Zoom & ActiveWindow.DisplayGridlines
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    TriedSettings = Done()
End Function

Public Function TriedWorkbook() As String
    On Error Resume Next
    Begin
    T "=Tries(15,20)"
    P Sheets(1).Visible & ThisWorkbook.Names("own").RefersTo & ActiveCell.Address
    TriedWorkbook = Done()
End Function

Public Function TriedMore() As String
    On Error Resume Next
    Begin
    T "=Tries(21,27)"
    P ActiveSheet.ProtectContents & Range("A1").Font.Bold & ThisWorkbook.Date1904
    TriedMore = Done()
End Function

Public Function TriedCalculation() As String
    On Error Resume Next
    Begin
    T "=Tries(28,29)"
    TriedCalculation = Done()
End Function

Public Function TriedLast() As String
    On Error Resume Next
    Begin
    T "=Tries(30,36)"
    P ActiveSheet.AutoFilterMode & ActiveSheet.ScrollArea & Application.Cursor & Application.DisplayAlerts & Range("A1").Locked & Rows(1).Hidden
    Application.Cursor = xlDefault
    Application.DisplayAlerts = True
    TriedLast = Done()
End Function

Public Function TriedEnd() As String
    On Error Resume Next
    Begin
    T "=Tries(37,41)"
    P Range("H1").MergeCells & Range("A1").Value & Application.Iteration
    Application.Iteration = False
    TriedEnd = Done()
End Function

Public Function TriedRest() As String
    On Error Resume Next
    Begin
    T "=Tries(42,45)"
    P Workbooks.Count & Sheets.Count
    TriedRest = Done()
End Function

Public Function TriedStyle() As String
    On Error Resume Next
    Begin
    T "=Tries(46,50)"
    P Application.ReferenceStyle
    Application.ReferenceStyle = xlA1
    TriedStyle = Done()
End Function

Public Function Looking() As String
    On Error Resume Next
    Dim i As Long
    Begin
    For i = 1 To 28
    T "=Looks(" & i & ")"
    Next
    Looking = Done()
End Function

'== Module2
Option Explicit
Public Type Pair
    a As Long
    b As Long
End Type
Public counted As Long

Public Function AsByte(ByVal x As Byte) As Byte
    AsByte = x
End Function
Public Function AsInteger(x As Integer) As Integer
    AsInteger = x
End Function
Public Function AsLong(ByVal x As Long) As Long
    AsLong = x
End Function
Public Function AsLongLong(ByVal x As LongLong) As LongLong
    AsLongLong = x
End Function
Public Function AsSingle(ByVal x As Single) As Single
    AsSingle = x
End Function
Public Function AsDecimal(ByVal x As Variant) As Variant
    AsDecimal = CDec(x)
End Function
Public Function AsFlag(ByVal x As Boolean) As Boolean
    AsFlag = x
End Function
Public Function AsMoney(ByVal x As Currency) As Currency
    AsMoney = x
End Function
Public Function AsDate(ByVal x As Date) As Date
    AsDate = x
End Function
Public Function AsText(x As String) As String
    AsText = x
End Function
Public Function AsObject(x As Object) As String
    AsObject = TypeName(x)
End Function
Public Function AsSheet(x As Worksheet) As String
    AsSheet = TypeName(x)
End Function
Public Function AsArray(x() As Variant) As String
    AsArray = LBound(x) & "-" & UBound(x)
End Function
Public Function AsNumbers(x() As Double) As String
    AsNumbers = LBound(x) & "-" & UBound(x)
End Function
Public Function AsMaybe(Optional x As Range) As String
    AsMaybe = TypeName(x)
End Function
Public Function AsFive(Optional x As Variant = 5) As String
    AsFive = TypeName(x) & x
End Function
Public Function AsWord(Optional ByVal x As String = "none", Optional ByVal y As Long) As String
    AsWord = x & y
End Function
Public Function AsShown(x As Variant) As String
    AsShown = Show(x)
End Function
Public Function AsHeld(ByVal x As Variant) As String
    AsHeld = TypeName(x)
End Function

Public Function Gives(ByVal n As Long) As Variant
    Dim a() As Variant, s(1 To 2) As String, d(0 To 1, 0 To 1) As Double, c As New Collection, three(1 To 2, 1 To 2, 1 To 2) As Long, b(1 To 2) As Boolean, t(1 To 2) As Date, r(1 To 2) As Variant
    Select Case n
        Case 1: Gives = a
        Case 2: s(1) = "a": s(2) = "b": Gives = s
        Case 3: d(0, 0) = 1.5: d(1, 1) = 2.5: Gives = d
        Case 4: Set Gives = c
        Case 5: Gives = three
        Case 6: b(1) = True: Gives = b
        Case 7: t(1) = 2: t(2) = 3: Gives = t
        Case 8: r(1) = Array(1, 2): r(2) = Array(3, 4): Gives = r
        Case 9: Set r(1) = Range("A1"): Set r(2) = Range("A2"): Gives = r
        Case 10: Set Gives = Nothing
        Case 11: Set Gives = Union(Range("A1"), Range("A3"))
        Case 12: Set Gives = Worksheets(1)
        Case 13: Gives = Range("A1:A3").Value
        Case 14: Gives = String$(32767, "x")
        Case 15: Gives = String$(32768, "x")
        Case 16: Gives = Array()
        Case 17: Gives = Array(1, CVErr(xlErrNA), "x")
        Case 18: Gives = Array(Empty, Empty)
        Case 19: Gives = Split("a,b,c", ",")
        Case 20: Gives = Array(1, Null)
        Case 21: Gives = ""
        Case 22: Gives = CDbl(1) / 3
        Case 23: Gives = "'5"
        Case 24: Gives = "=5"
        Case 25: Gives = #1/2/2020 6:00:00 AM#
        Case 26: Gives = True
        Case 27: Gives = Array(CDate(5), CCur(2.5), CDec(3.5), CByte(4), True)
        Case 28: Gives = -1E-320
    End Select
End Function

Public Function Restless(ByVal cell As Range, x As Variant) As Long
    If cell.Value Then Application.Volatile
    counted = counted + 1
    Restless = counted
End Function

Public Function Later(ByVal cell As String) As Variant
    Later = Range(cell).Value
End Function

Public Function LaterAlways(ByVal cell As String) As Variant
    Application.Volatile
    LaterAlways = Range(cell).Value
End Function

Public Function Stay( ) As Long
    Static n As Long
    n = n + 1
    Stay = n
End Function

Public Function Same(ByVal x As Double) As Double
    Same = 1
End Function

Public Property Get Prop(ByVal x As Double) As Double
    Prop = x + 1
End Property

Public Sub WithArgument(ByVal x As Double)
    counted = x
End Sub

Public Function Who( ) As String
    Who = TypeName(Application.Caller)
    If Who = "Range" Then Who = Who & Application.Caller.Address
End Function

Public Function IsBig(ByVal x As Double) As Boolean
    IsBig = x > 50
End Function

Private Sub Prepare()
    Sheet1.Activate
    Sheet1.Cells.Clear
    Range("A1").Value = 100
    Range("A2").Value = 3
    Range("A3").Value = "text"
    Range("B1").Value = True
    Range("A5").Select
    counted = 0
End Sub

Private Function Seen(ByVal cell As String) As String
    Seen = Show(Range(cell).Value)
End Function

Private Sub W(ByVal formula As String)
    Dim n As Long, s As String
    Range("D5:H9").ClearContents
    Range("D5").Formula2 = formula
    n = Err.Number
    Err.Clear
    s = formula & " " & Seen("D5")
    If n <> 0 Then s = s & " E" & n
    P s
End Sub

Public Function TypesTaken() As String
    On Error Resume Next
    Prepare
    W "=AsByte(255)"
    W "=AsByte(256)"
    W "=AsByte(-1)"
    W "=AsInteger(2.5)"
    W "=AsInteger(3.5)"
    W "=AsInteger(A2)"
    W "=AsInteger(""7"")"
    W "=AsInteger(""x"")"
    W "=AsLong(1E+10)"
    W "=AsLongLong(1E+10)"
    W "=AsSingle(0.1)"
    W "=AsDecimal(0.1)"
    W "=AsFlag(""TRUE"")"
    W "=AsFlag(""True"")"
    W "=AsFlag(""WAHR"")"
    W "=AsFlag(""x"")"
    W "=AsMoney(1.23456)"
    W "=AsDate(-1)"
    W "=AsDate(""1/2/2020"")"
    W "=AsDate(3000000)"
    W "=AsText(1.5)"
    W "=AsText(TRUE)"
    W "=AsText(A1)"
    W "=AsText(NA())"
    W "=AsObject(A1)"
    W "=AsObject(5)"
    W "=AsSheet(A1)"
    W "=AsArray({1,2,3})"
    W "=AsArray({1,2;3,4})"
    W "=AsArray(A1:A3)"
    W "=AsArray(5)"
    W "=AsNumbers({1,2,3})"
    W "=AsMaybe()"
    W "=AsMaybe(A1)"
    W "=AsMaybe(5)"
    W "=AsFive()"
    W "=AsFive(,)"
    W "=AsFive(7)"
    W "=AsWord()"
    W "=AsWord(,5)"
    W "=AsWord(""a"")"
    W "=AsShown({1,2,3})"
    W "=AsShown({1;2;3})"
    W "=AsShown({""a"",TRUE,#N/A})"
    W "=AsShown(NA())"
    W "=AsShown(#DIV/0!)"
    W "=AsShown(TODAY()>5)"
    W "=AsHeld(A1)"
    W "=AsHeld(A1:A2)"
    W "=AsHeld({1,2})"
    TypesTaken = Done()
End Function

Public Function TypesGiven() As String
    On Error Resume Next
    Dim i As Long
    Prepare
    For i = 1 To 13
    W "=Gives(" & i & ")"
    P Seen("E5") & Seen("D6") & Seen("E6")
    Next
    TypesGiven = Done()
End Function

Public Function TypesGivenLong() As String
    On Error Resume Next
    Prepare
    W "=LEN(Gives(14))"
    TypesGivenLong = Done()
End Function

Public Function TypesGivenLonger() As String
    On Error Resume Next
    Prepare
    W "=LEN(Gives(15))"
    TypesGivenLonger = Done()
End Function

Public Function TypesGiven2() As String
    On Error Resume Next
    Dim i As Variant
    Prepare
    For Each i In Array(16)
    W "=Gives(" & i & ")"
    P Seen("E5") & Seen("F5") & Seen("D6")
    Next
    TypesGiven2 = Done()
End Function

Public Function TypesGiven3() As String
    On Error Resume Next
    Dim i As Variant
    Prepare
    For Each i In Array(17, 18)
    W "=Gives(" & i & ")"
    P Seen("E5") & Seen("F5") & Seen("D6")
    Next
    TypesGiven3 = Done()
End Function

Public Function TypesGiven4() As String
    On Error Resume Next
    Dim i As Variant
    Prepare
    For Each i In Array(19)
    W "=Gives(" & i & ")"
    P Seen("E5") & Seen("F5") & Seen("D6")
    Next
    TypesGiven4 = Done()
End Function

Public Function TypesGiven5() As String
    On Error Resume Next
    Dim i As Variant
    Prepare
    For Each i In Array(20)
    W "=Gives(" & i & ")"
    P Seen("E5") & Seen("F5") & Seen("D6")
    Next
    TypesGiven5 = Done()
End Function

Public Function TypesGiven6() As String
    On Error Resume Next
    Dim i As Variant
    Prepare
    For Each i In Array(21, 22, 23, 24)
    W "=Gives(" & i & ")"
    P Seen("E5") & Seen("F5") & Seen("D6")
    Next
    TypesGiven6 = Done()
End Function

Public Function TypesGiven7() As String
    On Error Resume Next
    Dim i As Variant
    Prepare
    For Each i In Array(25, 26)
    W "=Gives(" & i & ")"
    P Seen("E5") & Seen("F5") & Seen("D6")
    Next
    TypesGiven7 = Done()
End Function

Public Function TypesGiven8() As String
    On Error Resume Next
    Dim i As Variant
    Prepare
    For Each i In Array(27)
    W "=Gives(" & i & ")"
    P Seen("E5") & Seen("F5") & Seen("D6")
    Next
    TypesGiven8 = Done()
End Function

Public Function TypesGiven9() As String
    On Error Resume Next
    Dim i As Variant
    Prepare
    For Each i In Array(28)
    W "=Gives(" & i & ")"
    P Seen("E5") & Seen("F5") & Seen("D6")
    Next
    TypesGiven9 = Done()
End Function

Public Function VolatileSometimes() As String
    On Error Resume Next
    Prepare
    Range("D1").Formula = "=Restless(B1,A1)"
    P counted
    Range("A2").Value = 1
    P counted
    Range("B1").Value = False
    P counted
    Range("A2").Value = 2
    P counted
    Range("A2").Value = 3
    P counted
    Range("D1").Formula = "=Restless(B1,A1)"
    P counted
    Range("A2").Value = 4
    P counted
    Range("D1").ClearContents
    VolatileSometimes = Done()
End Function

Public Function ReadLater() As String
    On Error Resume Next
    Prepare
    Range("D1").Formula = "=Later(""D2"")"
    P Seen("D1")
    Range("D2").Formula = "=A1+1"
    P Seen("D1")
    Range("A1").Value = 5
    P Seen("D1")
    Application.Calculate
    P Seen("D1")
    Application.CalculateFull
    P Seen("D1")
    Range("D1").Formula = "=LaterAlways(""D2"")"
    P Seen("D1")
    Range("A1").Value = 6
    P Seen("D1")
    Range("A1").Value = 7
    P Seen("D1")
    Range("D1:D2").ClearContents
    ReadLater = Done()
End Function

Public Function StaticOnes() As String
    On Error Resume Next
    Prepare
    Range("D1").Formula = "=Stay()"
    P Seen("D1")
    Range("D1").Formula = "=Stay()"
    P Seen("D1")
    Range("D1").ClearContents
    StaticOnes = Done()
End Function

Public Function Ambiguous() As String
    On Error Resume Next
    Prepare
    W "=Same(1)"
    W "=Module2.Same(1)"
    W "=Module3.Same(1)"
    W "=Prop(1)"
    W "=WithArgument(5)"
    P counted
    W "=OnlyThree(5)"
    W "=Module3.OnlyThree(5)"
    W "=counted"
    W "=counted()"
    Ambiguous = Done()
End Function

Public Function Lifted() As String
    On Error Resume Next
    Prepare
    Range("D5:D7").FormulaArray = "=Later(""A1"")"
    P Seen("D5") & Seen("D7")
    Range("D5:D7").ClearContents
    W "=SUM(IsBig(A1:A2)*1)"
    W "=MAP(A1:A2,LAMBDA(x,IsBig(x)))"
    P Seen("D6")
    W "=LET(x,A1,IsBig(x))"
    W "=SUMPRODUCT(--IsBig(A1))"
    W "=IF(IsBig(A1),""big"",""small"")"
    W "=MAP(A1:A2,IsBig)"
    Lifted = Done()
End Function

Public Function InNames() As String
    On Error Resume Next
    Prepare
    ThisWorkbook.Names.Add "big", "=IsBig(Sheet1!$A$1)"
    W "=big"
    W "=NOT(big)"
    ThisWorkbook.Names.Add "whoIsIt", "=Who()"
    W "=whoIsIt"
    W "=Who()"
    P Show(Evaluate("Who()"))
    P Show(Evaluate("whoIsIt"))
    Range("A1").Value = 1
    W "=big"
    ThisWorkbook.Names("big").Delete
    ThisWorkbook.Names("whoIsIt").Delete
    InNames = Done()
End Function

Public Function InConditions() As String
    On Error Resume Next
    Prepare
    Range("A1:A2").FormatConditions.Add Type:=xlExpression, Formula1:="=IsBig(A1)"
    Range("A1:A2").FormatConditions(1).Interior.Color = 255
    P Range("A1").DisplayFormat.Interior.Color
    P Range("A2").DisplayFormat.Interior.Color
    Range("A2").Value = 60
    P Range("A2").DisplayFormat.Interior.Color
    Range("A1:A2").FormatConditions.Delete
    InConditions = Done()
End Function

Public Function InValidation() As String
    On Error Resume Next
    Prepare
    Range("A1").Validation.Add Type:=xlValidateCustom, Formula1:="=IsBig(A1)"
    P Err.Number
    P Range("A1").Validation.Value
    Range("A1").Value = 5
    P Range("A1").Validation.Value
    Range("A1").Validation.Delete
    InValidation = Done()
End Function

Public Function NamedOtherwise() As String
    On Error Resume Next
    Prepare
    Range("D1").Formula = "=Module2.IsBig(A1)"
    P Range("D1").Formula
    Range("D1").Formula = "=Questions.xlsm!IsBig(A1)"
    P Range("D1").Formula
    Range("D1").Formula = "='Questions.xlsm'!Module2.IsBig(A1)"
    P Range("D1").Formula
    Range("D1").Formula = "=Nowhere.xlsm!IsBig(A1)"
    P Seen("D1")
    Range("D1").ClearContents
    NamedOtherwise = Done()
End Function

'== Module3
Option Private Module
Option Explicit

Public Function Same(ByVal x As Double) As Double
    Same = 2
End Function

Public Function OnlyThree(ByVal x As Double) As Double
    OnlyThree = 3
End Function

Private Function PathOfCopy() As String
    PathOfCopy = Environ$("TEMP") & "\freeslate-f.xlsm"
End Function

Private Sub T(ByVal formula As String, ByVal target As Range)
    target.Formula = formula
    P formula & " " & Show(target.Value)
End Sub

Public Function FromOthers() As String
    On Error Resume Next
    Dim w As Workbook, n As Workbook, s As String
    Kill PathOfCopy()
    Err.Clear
    ThisWorkbook.SaveCopyAs PathOfCopy()
    P 0
    Set w = Workbooks.Open(PathOfCopy())
    P w.Name
    Set n = Workbooks.Add
    n.Worksheets(1).Range("A1").Value = 100
    T "=IsBig(A1)", n.Worksheets(1).Range("B1")
    T "=freeslate-f.xlsm!IsBig(A1)", n.Worksheets(1).Range("B2")
    P n.Worksheets(1).Range("B2").Formula
    T "='freeslate-f.xlsm'!IsBig(A1)", n.Worksheets(1).Range("B3")
    P n.Worksheets(1).Range("B3").Formula
    T "='freeslate-f.xlsm'!Module2.IsBig(A1)", n.Worksheets(1).Range("B4")
    P n.Worksheets(1).Range("B4").Formula
    T "='freeslate-f.xlsm'!OnlyThree(1)", n.Worksheets(1).Range("B5")
    T "='freeslate-f.xlsm'!Unseen()", n.Worksheets(1).Range("B6")
    T "='freeslate-f.xlsm'!nowhere(1)", n.Worksheets(1).Range("B7")
    P Application.Run("'freeslate-f.xlsm'!IsBig", 100)
    P UBound(n.LinkSources(xlExcelLinks))
    n.Worksheets(1).Range("A1").Value = 1
    P n.Worksheets(1).Range("B2").Value
    w.IsAddin = True
    n.Worksheets(1).Range("B1").ClearContents
    T "=IsBig(A1)", n.Worksheets(1).Range("B1")
    P n.Worksheets(1).Range("B1").Formula
    P n.Worksheets(1).Range("B2").Formula
    T "=OnlyThree(1)", n.Worksheets(1).Range("B8")
    n.Worksheets(1).Range("A1").Value = 100
    P n.Worksheets(1).Range("B1").Value & n.Worksheets(1).Range("B2").Value
    w.Close False
    s = n.Worksheets(1).Range("B2").Formula
    P Right$(s, 27)
    P Show(n.Worksheets(1).Range("B2").Value) & Show(n.Worksheets(1).Range("B1").Value)
    n.Worksheets(1).Range("A1").Value = 1
    P Show(n.Worksheets(1).Range("B2").Value) & Show(n.Worksheets(1).Range("B1").Value)
    s = n.Worksheets(1).Range("B1").Formula
    P Right$(s, 10)
    n.Close False
    Kill PathOfCopy()
    FromOthers = Done()
End Function
