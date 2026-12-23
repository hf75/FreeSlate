' Functions of modules in formulas: numbers that are none, and what a formula makes of them.
'== Module1
Option Explicit

Public Function InDouble(ByVal a As Double, ByVal b As Double) As Double
    InDouble = a / b
End Function
Public Function InVariant(ByVal a As Double, ByVal b As Double) As Variant
    InVariant = a / b
End Function
Public Function InSingle(ByVal a As Double, ByVal b As Double) As Single
    InSingle = a / b
End Function
Public Function InLong(ByVal a As Double, ByVal b As Double) As Long
    InLong = a / b
End Function
Public Function InText(ByVal a As Double, ByVal b As Double) As String
    InText = a / b
End Function
Public Function InMoney(ByVal a As Double, ByVal b As Double) As Currency
    InMoney = a / b
End Function
Public Function InFlag(ByVal a As Double, ByVal b As Double) As Boolean
    InFlag = a / b > 5
End Function
Public Function ByReference(a As Double, b As Double) As Double
    ByReference = a / b
End Function
Public Function OfVariants(a, b) As Double
    OfVariants = a / b
End Function
Public Function OfVariantsToo(a, b)
    OfVariantsToo = a / b
End Function
Public Function OfWhole(ByVal a As Long, ByVal b As Long) As Double
    OfWhole = a / b
End Function
Public Function ThroughLocal(ByVal a As Double, ByVal b As Double) As Double
    Dim q As Double
    q = a / b
    ThroughLocal = q
End Function
Public Function GoesOn(ByVal a As Double, ByVal b As Double) As Double
    GoesOn = a / b
    GoesOn = GoesOn + 1
End Function
Public Function Replaced(ByVal a As Double, ByVal b As Double) As Double
    Dim q As Double
    q = a / b
    Replaced = 7
End Function
Public Function Mixed(ByVal a As Double, ByVal b As Double) As Double
    Mixed = 1 + a / b
End Function
Public Function Constant(ByVal a As Double) As Double
    Constant = a / 0
End Function
Public Function Called(ByVal a As Double, ByVal b As Double) As Double
    Called = InDouble(a, b)
End Function
Public Function CalledAndAdded(ByVal a As Double, ByVal b As Double) As Double
    Dim q As Double
    q = InDouble(a, b)
    CalledAndAdded = q + 1
End Function
Public Function Resumes(ByVal a As Double, ByVal b As Double) As Double
    On Error Resume Next
    Resumes = 5
    Resumes = a / b
    If Err.Number <> 0 Then Resumes = Err.Number
End Function
Public Function Goes(ByVal a As Double, ByVal b As Double) As Double
    On Error GoTo Wrong
    Goes = a / b
    Exit Function
Wrong:
    Goes = -Err.Number
End Function
Public Function Multiplied(ByVal a As Double, ByVal b As Double) As Double
    Multiplied = a * b
End Function
Public Function ProductOfVariants(a, b)
    ProductOfVariants = a * b
End Function
Public Function Added(ByVal a As Double, ByVal b As Double) As Double
    Added = a + b
End Function
Public Function Raise2(ByVal a As Double, ByVal b As Double) As Double
    Raise2 = a ^ b
End Function
Public Function Natural(ByVal a As Double) As Double
    Natural = Exp(a)
End Function
Public Function Logarithm(ByVal a As Double) As Double
    Logarithm = Log(a)
End Function
Public Function Root(ByVal a As Double) As Double
    Root = Sqr(a)
End Function
Public Function Whole(ByVal a As Double) As Integer
    Whole = a
End Function
Public Function TextOf(ByVal a As String) As Double
    TextOf = a
End Function
Public Function Raised(ByVal n As Long) As Double
    Err.Raise n
End Function
Public Function RaisedInVariant(ByVal n As Long)
    Err.Raise n
End Function
Public Function RaisedLater(ByVal n As Long) As Double
    RaisedLater = 5
    Err.Raise n
End Function
Public Function SheetNowhere( ) As Long
    SheetNowhere = Worksheets("nowhere").Index
End Function

Public Function Doubled(ByVal a As Double) As Double
    Dim q As Double
    q = a * a
    Doubled = 5
End Function
Public Function Kept(ByVal a As Double) As Double
    Dim q As Double
    q = a * a
    Kept = q
End Function
Public Function Compared(ByVal a As Double) As Boolean
    Compared = a * a > 5
End Function
Public Function Counted(ByVal a As Double) As Long
    On Error Resume Next
    Dim q As Double
    q = a * a
    Counted = Err.Number
End Function

Private Sub T(ByVal formula As String)
    Dim s As String
    Err.Clear
    Range("D5").ClearContents
    Range("D5").Formula = formula
    s = Err.Number
    Err.Clear
    P formula & " " & Show(Range("D5").Value) & " " & s
End Sub

Private Sub Begin()
    Sheet1.Activate
    Sheet1.Cells.Clear
    Range("A1").Value = 100
    Range("A2").Value = 0
    Range("A3").Value = 4
End Sub

Public Function ResultTypes() As String
    On Error Resume Next
    Begin
    T "=InDouble(100,4)"
    T "=InDouble(100,0)"
    T "=InVariant(100,0)"
    T "=InSingle(100,0)"
    T "=InLong(100,0)"
    T "=InText(100,0)"
    T "=InMoney(100,0)"
    T "=InFlag(100,0)"
    ResultTypes = Done()
End Function

Public Function ZeroByZero() As String
    On Error Resume Next
    Begin
    T "=InDouble(0,0)"
    T "=InVariant(0,0)"
    T "=InSingle(0,0)"
    T "=OfVariants(0,0)"
    T "=OfVariantsToo(0,0)"
    T "=InDouble(-1,0)"
    T "=InDouble(1,1/10^300/10^20)"
    ZeroByZero = Done()
End Function

Public Function ArgumentTypes() As String
    On Error Resume Next
    Begin
    T "=ByReference(100,0)"
    T "=OfVariants(100,0)"
    T "=OfVariantsToo(100,0)"
    T "=OfWhole(100,0)"
    T "=InDouble(A1,A2)"
    T "=OfVariants(A1,A2)"
    T "=OfVariantsToo(A1,A2)"
    T "=ByReference(A1,A2)"
    ArgumentTypes = Done()
End Function

Public Function InTheMiddle() As String
    On Error Resume Next
    Begin
    T "=ThroughLocal(100,0)"
    T "=GoesOn(100,0)"
    T "=Replaced(100,0)"
    T "=Mixed(100,0)"
    T "=Constant(100)"
    T "=Called(100,0)"
    T "=CalledAndAdded(100,0)"
    T "=Resumes(100,0)"
    T "=Goes(100,0)"
    InTheMiddle = Done()
End Function

Public Function TooLarge() As String
    On Error Resume Next
    Begin
    T "=Multiplied(1E300,1E300)"
    T "=Multiplied(-1E300,1E300)"
    T "=ProductOfVariants(1E300,1E300)"
    T "=Added(9.9E307,9.9E307)"
    T "=Raise2(10,400)"
    T "=Raise2(0,-1)"
    T "=Raise2(-8,1/3)"
    T "=Natural(1000)"
    T "=Logarithm(0)"
    T "=Logarithm(-1)"
    T "=Root(-1)"
    T "=Whole(40000)"
    T "=TextOf(""x"")"
    TooLarge = Done()
End Function

Public Function TooLargeInside() As String
    Dim r As Variant
    On Error Resume Next
    Begin
    T "=Doubled(1E300)"
    T "=Kept(1E300)"
    T "=Compared(1E300)"
    T "=Counted(1E300)"
    r = Empty: r = Counted(1E+300): P r
    r = Empty: r = Compared(1E+300): P r
    TooLargeInside = Done()
End Function

Public Function RaisedNumbers() As String
    On Error Resume Next
    Dim i As Variant
    Begin
    For Each i In Array(6, 11, 13)
    T "=Raised(" & i & ")"
    T "=RaisedInVariant(" & i & ")"
    T "=RaisedLater(" & i & ")"
    Next
    RaisedNumbers = Done()
End Function

Public Function Nowhere() As String
    On Error Resume Next
    Begin
    T "=SheetNowhere()"
    Nowhere = Done()
End Function

Public Function FromAMacro() As String
    Dim r As Variant
    On Error Resume Next
    Begin
    r = Empty: r = InDouble(100, 4): P r
    r = Empty: r = InDouble(100, 0): P r
    r = Empty: r = InDouble(0, 0): P r
    r = Empty: r = InVariant(100, 0): P r
    r = Empty: r = ThroughLocal(100, 0): P r
    r = Empty: r = Multiplied(1E+300, 1E+300): P r
    r = Empty: r = ProductOfVariants(1E+300, 1E+300): P r
    r = Empty: r = Raise2(10, 400): P r
    r = Empty: r = Raise2(0, -1): P r
    r = Empty: r = Added(1.7E+308, 1.7E+308): P r
    r = Empty: r = Doubled(1E+300): P r
    r = Empty: r = Kept(1E+300): P r
    FromAMacro = Done()
End Function

Public Function Evaluated() As String
    On Error Resume Next
    Dim v As Variant
    Begin
    v = Evaluate("InDouble(100,4)")
    P v
    v = Evaluate("IFERROR(InDouble(100,0),5)")
    Err.Clear
    P v
    Evaluated = Done()
End Function

Public Function EvaluatedWrong() As String
    On Error Resume Next
    Dim v As Variant
    Begin
    v = Evaluate("InDouble(100,0)")
    Err.Clear
    P v
    EvaluatedWrong = Done()
End Function

Public Function InFormulas() As String
    On Error Resume Next
    Begin
    T "=IFERROR(InDouble(1,0),""caught"")"
    T "=ERROR.TYPE(InDouble(1,0))"
    T "=ERROR.TYPE(InVariant(1,0))"
    T "=ERROR.TYPE(Multiplied(1E300,1E300))"
    T "=InDouble(1,0)+1"
    T "=SUM(InDouble(1,0),1)"
    InFormulas = Done()
End Function
