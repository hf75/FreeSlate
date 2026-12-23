' Functions of modules in formulas: what they are given, what they give, when they are calculated.
'== Module1
Option Explicit
Public calls As Long
Public seen As String

Public Function Tax(ByVal amount As Double, Optional ByVal rate As Double = 0.19) As Double
    Tax = amount * rate
End Function

Public Function KindOf(x As Variant) As String
    KindOf = TypeName(x)
End Function

Public Function KindsOf(ParamArray x() As Variant) As String
    Dim i As Long
    KindsOf = UBound(x) & ":"
    For i = LBound(x) To UBound(x)
        KindsOf = KindsOf & TypeName(x(i)) & ","
    Next
End Function

Public Function IsMissed(Optional x As Variant) As Boolean
    IsMissed = IsMissing(x)
End Function

Public Function SumOf(r As Range) As Double
    Dim c As Range
    For Each c In r.Cells
        If IsNumeric(c.Value) Then SumOf = SumOf + c.Value
    Next
End Function

Public Function WhereFrom( ) As String
    WhereFrom = TypeName(Application.Caller) & Application.Caller.Address & Application.ThisCell.Address & Application.Caller.Parent.Name & ActiveCell.Address
End Function

Public Function Counted(x As Variant) As Long
    calls = calls + 1
    Counted = calls
End Function

Public Function Restless(x As Variant) As Long
    Application.Volatile
    calls = calls + 1
    Restless = calls
End Function

Public Function Calm(x As Variant) As Long
    Application.Volatile False
    calls = calls + 1
    Calm = calls
End Function

Public Function Quotient(ByVal a As Double, ByVal b As Double) As Double
    Quotient = a / b
End Function

Public Function NotThere( ) As Variant
    NotThere = CVErr(xlErrNA)
End Function

Public Function ManyOf(ByVal n As Long) As Variant
    Dim v() As Variant, i As Long
    ReDim v(1 To n)
    For i = 1 To n
        v(i) = i * i
    Next
    ManyOf = v
End Function

Public Function TableOf(ByVal n As Long, ByVal m As Long) As Variant
    Dim v() As Double, i As Long, j As Long
    ReDim v(1 To n, 1 To m)
    For i = 1 To n
        For j = 1 To m
            v(i, j) = i * 10 + j
        Next
    Next
    TableOf = v
End Function

Public Function FromZero( ) As Variant
    FromZero = Array("a", 2, True, Empty, Null)
End Function

Public Function Below(r As Range) As Range
    Set Below = r.Offset(1, 0)
End Function

Public Function AsVariantRange(r As Range) As Variant
    Set AsVariantRange = r
End Function

Public Function Writes(r As Range) As String
    On Error Resume Next
    r.Value = 5
    Writes = "a" & Err.Number
    Err.Clear
    Range("H1").Value = 5
    Writes = Writes & " b" & Err.Number
    Err.Clear
    Range("H1").Interior.Color = vbRed
    Writes = Writes & " c" & Err.Number
    Err.Clear
    Range("H1").Select
    Writes = Writes & " d" & Err.Number
    Err.Clear
    ActiveSheet.Name = "Changed"
    Writes = Writes & " e" & Err.Number
    Err.Clear
    Worksheets.Add
    Writes = Writes & " f" & Err.Number
    Err.Clear
    Application.StatusBar = "x"
    Writes = Writes & " g" & Err.Number
    Err.Clear
    ThisWorkbook.Names.Add "made", "=1"
    Writes = Writes & " h" & Err.Number
End Function

Public Function WritesPlainly(r As Range) As Double
    r.Value = 5
    WritesPlainly = 1
End Function

Public Function OfDay( ) As Date
    OfDay = DateSerial(2020, 1, 2)
End Function

Public Function OfMoney( ) As Currency
    OfMoney = 12.5
End Function

Public Function OfNothing( ) As Variant
End Function

Public Function OfNull( ) As Variant
    OfNull = Null
End Function

Public Function OfObject( ) As Variant
    Set OfObject = Application
End Function

Public Function OfText(ByVal s As String) As String
    OfText = "<" & s & ">"
End Function

Public Function OfWhole(ByVal n As Integer) As Integer
    OfWhole = n
End Function

Public Function OfDate(ByVal d As Date) As String
    OfDate = Format$(d, "yyyy-mm-dd")
End Function

Public Function OfFlag(ByVal b As Boolean) As String
    OfFlag = CStr(CInt(b))
End Function

Public Function Changes(x As Variant) As Variant
    x = 99
    Changes = x
End Function

Public Function Again(ByVal n As Long) As Double
    If n <= 1 Then Again = 1 Else Again = n * Again(n - 1)
End Function

Public Function Reads( ) As Variant
    Reads = Range("A1").Value
End Function

Public Function ReadsArray(x As Variant) As String
    Dim v As Variant
    v = x
    ReadsArray = TypeName(v)
    If IsArray(v) Then ReadsArray = ReadsArray & UBound(v, 1) & UBound(v, 2) & TypeName(v(1, 1))
End Function

Public Function DaysOf(r As Range) As Variant
    DaysOf = r.Value2
End Function

Public Function Sum(x As Double) As Double
    Sum = -x
End Function

Public Function R1C1Name( ) As Long
    R1C1Name = 5
End Function

Public Function AB12( ) As Long
    AB12 = 12
End Function

Private Function Unseen( ) As Long
    Unseen = 1
End Function

Public Sub NoFunction()
End Sub

Public Function Stops( ) As Double
    End
End Function

Public Function Errs( ) As Double
    Err.Raise 5000, , "x"
End Function

Private Function Got(ByVal cell As String) As String
    Got = Show(Range(cell).Value)
End Function

Private Sub Begin()
    Sheet1.Activate
    Sheet1.Cells.Clear
    Range("A1").Value = 100
    Range("A2").Value = 3
    Range("A3").Value = "text"
    Range("B1").Value = True
    Range("A5").Select
    calls = 0
End Sub

' A formula and what it is worth.
Private Sub T(ByVal formula As String)
    Dim n As Long
    Err.Clear
    Range("D5").ClearContents
    Range("D5").Formula = formula
    n = Err.Number
    Err.Clear
    If n <> 0 Then P formula & " E" & n Else P formula & " " & Show(Range("D5").Value)
End Sub

Public Function Simple() As String
    On Error Resume Next
    Begin
    T "=Tax(A1)"
    T "=Tax(A1,0.5)"
    T "=tax(A1,A2)"
    T "=Tax(A3)"
    T "=Tax()"
    T "=Tax(1,2,3)"
    T "=Tax(A1,)"
    T "=Tax(A1:A2)"
    T "=Tax(""5"")"
    T "=Tax(TRUE)"
    T "=Tax(A9)"
    T "=Tax(1/0)"
    T "=Tax(A1)+1"
    T "=Module1.Tax(A1)"
    T "=Questions.xlsm!Tax(A1)"
    T "=Quotient(1,0)"
    T "=NotThere()"
    T "=IFERROR(NotThere(),5)"
    T "=Errs()"
    T "=Again(5)"
    T "=OfNothing()"
    T "=OfNull()"
    T "=OfObject()"
    T "=OfDay()"
    P Range("D5").NumberFormat
    Range("D5").Clear
    T "=OfMoney()"
    P Range("D5").NumberFormat
    Range("D5").Clear
    T "=OfText(A1)"
    T "=OfText(A9)"
    T "=OfText(A1:A2)"
    T "=OfText(B1)"
    T "=OfWhole(2.5)"
    T "=OfWhole(40000)"
    T "=OfDate(43832)"
    T "=OfDate(""2020-01-02"")"
    T "=OfFlag(5)"
    T "=OfFlag(A3)"
    T "=Unseen()"
    T "=NoFunction()"
    T "=Nothing_there()"
    T "=Changes(A1)"
    P Range("A1").Value
    T "=Reads()"
    T "=Sum(5)"
    T "=AB12()"
    T "=R1C1Name()"
    T "=OfSheet(1)"
    T "=Sheet1.OfSheet(1)"
    T "=OfSheet2()"
    Simple = Done()
End Function

Public Function Arguments() As String
    On Error Resume Next
    Begin
    T "=KindOf(1)"
    T "=KindOf(1.5)"
    T "=KindOf(""x"")"
    T "=KindOf(TRUE)"
    T "=KindOf(A1)"
    T "=KindOf(A1:B2)"
    T "=KindOf({1,2})"
    T "=KindOf(A1+1)"
    T "=KindOf(A1&""x"")"
    T "=KindOf(A9)"
    T "=KindOf(NA())"
    T "=KindOf()"
    T "=KindOf(A1:A2*2)"
    T "=KindOf(INDIRECT(""A1""))"
    T "=KindOf(OFFSET(A1,1,0))"
    T "=KindOf(IF(TRUE,A1))"
    T "=KindOf(+A1)"
    T "=KindOf((A1,B1))"
    T "=KindOf(TODAY())"
    T "=KindsOf()"
    T "=KindsOf(1,,A1)"
    T "=KindsOf(1,""x"",A1:A2,{1;2})"
    T "=IsMissed()"
    T "=IsMissed(A1)"
    T "=IsMissed(A9)"
    T "=KindsOf(,)"
    T "=ReadsArray({1,2;3,4})"
    T "=ReadsArray({1,2,3})"
    T "=ReadsArray(A1:B3)"
    T "=ReadsArray(A1:A2*2)"
    T "=ReadsArray(5)"
    T "=SumOf(A1:A3)"
    T "=SumOf(A1)"
    T "=SumOf(5)"
    T "=SumOf({1,2})"
    T "=SumOf(A1:A2,1)"
    T "=SumOf((A1,A2))"
    T "=SumOf(Sheet1!A1:A2)"
    Arguments = Done()
End Function

Public Function Results() As String
    On Error Resume Next
    Dim i As Integer
    Begin
    T "=Below(A1)"
    T "=SUM(Below(A1))"
    T "=ROW(Below(A1))"
    T "=AsVariantRange(A1:A2)"
    T "=SUM(AsVariantRange(A1:A2))"
    T "=SUM(ManyOf(3))"
    T "=INDEX(ManyOf(3),2)"
    T "=SUM(TableOf(2,3))"
    T "=COLUMNS(TableOf(2,3))"
    T "=ROWS(ManyOf(4))"
    T "=ManyOf(3)"
    Range("D5:H9").ClearContents
    Range("D5").Formula2 = "=ManyOf(3)"
    P Range("D5").Value & "," & Range("E5").Value & "," & Range("F5").Value
    Range("D5").Formula2 = "=TableOf(2,3)"
    P Range("D5").Value & "," & Range("E5").Value & "," & Range("F6").Value
    Range("D5").Formula2 = "=FromZero()"
    P Got("D5") & Got("E5") & Got("F5") & Got("G5") & Got("H5")
    Range("D5").Formula2 = "=Below(A1:B1)"
    P Got("D5") & Got("E5")
    Range("D5").ClearContents
    Range("D5:F5").FormulaArray = "=ManyOf(2)"
    P Got("D5") & Got("E5") & Got("F5")
    Range("D5:F5").ClearContents
    T "=DaysOf(A1:A2)"
    T "=ManyOf(0)"
    Results = Done()
End Function

Public Function FromWhere() As String
    On Error Resume Next
    Begin
    Range("C7").Formula = "=WhereFrom()"
    P Range("C7").Value
    Range("C8:C9").FormulaArray = "=WhereFrom()"
    P Range("C8").Value
    Range("C8:C9").ClearContents
    Range("E2").Formula = "=1+LEN(WhereFrom())"
    P Range("E2").Value
    P Evaluate("WhereFrom()")
    FromWhere = Done()
End Function

Public Function CountedCalls() As String
    On Error Resume Next
    Begin
    Range("D1").Formula = "=Counted(A1)"
    P calls & " " & Range("D1").Value
    Range("A2").Value = 9
    P calls
    Range("A1").Value = 5
    P calls
    Range("A1").Value = 5
    P calls
    Application.Calculate
    P calls
    Application.CalculateFull
    P calls
    Range("D1").Calculate
    P calls
    Range("D2").Formula = "=Restless(1)"
    P calls
    Range("A2").Value = 10
    P calls
    Range("D2").Formula = "=Calm(1)"
    P calls
    Range("A2").Value = 11
    P calls
    Range("D2").ClearContents
    Range("D1:D3").Formula = "=Counted(A1)"
    P calls
    Range("D1:D3").ClearContents
    Range("D1").Formula = "=Counted(A1)+Counted(A1)"
    P calls
    Range("D1").Formula = "=IF(A1=5,1,Counted(A1))"
    P calls
    Range("D1").Formula = "=Counted(D2)"
    Range("D2").Formula = "=A1+1"
    P calls
    Range("A1").Value = 6
    P calls & " " & Range("D1").Value
    Range("D1").ClearContents
    P calls
    CountedCalls = Done()
End Function

Public Function Chained() As String
    On Error Resume Next
    Begin
    Range("D1").Formula = "=Tax(D2)"
    Range("D2").Formula = "=Tax(D3)"
    Range("D3").Formula = "=A1*2"
    P Range("D1").Value
    Range("A1").Value = 200
    P Range("D1").Value
    Range("E1").Formula = "=Tax(E1)"
    P Got("E1")
    Range("E1").ClearContents
    Range("A1").Value = 1
    Range("E1").Formula = "=Reads()"
    Range("A1").Value = 2
    P Got("E1")
    Chained = Done()
End Function

Public Function WithinFunctions() As String
    On Error Resume Next
    Begin
    Range("D1").Formula = "=Writes(A1)"
    P Range("D1").Value
    P Range("A1").Value & Show(Range("H1").Value) & ActiveSheet.Name & Worksheets.Count & ActiveCell.Address
    Application.StatusBar = False
    Range("D1").Formula = "=WritesPlainly(A1)"
    P Got("D1")
    P Range("A1").Value
    Range("D1").ClearContents
    WithinFunctions = Done()
End Function

Public Function Written() As String
    On Error Resume Next
    Begin
    Range("D1").Formula = "=tax( a1 , 0.5)"
    P Range("D1").Formula
    P Range("D1").FormulaLocal
    P Range("D1").FormulaR1C1
    Range("D1").Formula = "=unknown_One(a1)"
    P Range("D1").Formula & Got("D1")
    Range("D1").FormulaLocal = "=tax(a1;0,5)"
    P Range("D1").Formula & Got("D1")
    Range("D1:D3").Formula = "=Tax(A1)"
    P Range("D2").Formula & Got("D3")
    Range("D1:D3").ClearContents
    Written = Done()
End Function

Public Function Described() As String
    On Error Resume Next
    Begin
    Application.MacroOptions Macro:="Tax", Description:="The tax of an amount": P 0
    Application.MacroOptions Macro:="Tax", Category:=1: P 0
    Application.MacroOptions Macro:="Tax", Category:="Own functions": P 0
    Application.MacroOptions Macro:="Tax", ArgumentDescriptions:=Array("the amount", "the rate"): P 0
    Application.MacroOptions Macro:="Nothing", Description:="x": P 0
    Application.MacroOptions Macro:="NoFunction", HasShortcutKey:=True, ShortcutKey:="t": P 0
    Described = Done()
End Function
'== Sheet1
Public Function OfSheet(ByVal x As Double) As Double
    OfSheet = x * 2
End Function
'== Second
Option Private Module
Public Function OfSheet2( ) As Double
    OfSheet2 = 2
End Function
