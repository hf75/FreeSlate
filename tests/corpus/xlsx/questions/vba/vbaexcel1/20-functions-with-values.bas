' Worksheet functions given what macros have: arrays with gaps, dates, ranges of several areas and of two workbooks, functions of the application itself.
'== Module1
Option Explicit

Private Sub Begin()
    Sheet1.Cells.Clear
    Sheet1.Range("A1:C1").Value = Array("Name", "Amount", "Day")
    Sheet1.Range("A2:C2").Value = Array("ab", 5, 43831)
    Sheet1.Range("A3:C3").Value = Array("cd", 7.25, 43900)
    Sheet1.Range("A4:C4").Value = Array("ab", 11, 44000)
    Sheet1.Range("A5:C5").Value = Array("ef", "x", 44100)
    Sheet1.Range("C2:C5").NumberFormat = "dd.mm.yyyy"
    Sheet1.Range("D9").Formula = "=NA()"
    Sheet1.Activate
End Sub

Private Function Size(v As Variant) As String
    On Error Resume Next
    Size = TypeName(v)
    If Not IsArray(v) Then Exit Function
    Size = Size & LBound(v) & ":" & UBound(v)
    Dim n As Long
    n = UBound(v, 2)
    If Err.Number = 0 Then Size = Size & "," & LBound(v, 2) & ":" & n
    Err.Clear
End Function

Public Function GapsInArrays() As String
    Dim r As Variant
    On Error Resume Next
    Dim v As Variant
    Begin
    r = Empty: r = WorksheetFunction.CountA(Array(Empty, 1, "")): P r
    r = Empty: r = WorksheetFunction.CountA(Array(Empty, Empty)): P r
    r = Empty: r = WorksheetFunction.CountA(Range("A6:C9").Value): P r
    r = Empty: r = WorksheetFunction.CountA(Range("A5:C6").Value): P r
    r = Empty: r = WorksheetFunction.CountA(Empty): P r
    r = Empty: r = WorksheetFunction.CountA(""): P r
    r = Empty: r = WorksheetFunction.Count(Array(1, "2", True, Empty, #1/2/2020#)): P r
    r = Empty: r = WorksheetFunction.Sum(Array(1, "2", True, Empty, #1/2/2020#)): P r
    r = Empty: r = WorksheetFunction.Sum(Array(1, "x")): P r
    r = Empty: r = WorksheetFunction.Sum(Array(1, Null)): P r
    r = Empty: r = WorksheetFunction.Sum(Array(1, CVErr(2042))): P r
    r = Empty: r = WorksheetFunction.Average(Array(1, Empty, 3)): P r
    r = Empty: r = WorksheetFunction.Max(Array("5", 3)): P r
    r = Empty: r = WorksheetFunction.Sum(Array()): P r
    ReDim v(0 To 2)
    v(1) = 4
    r = Empty: r = WorksheetFunction.Sum(v): P r
    r = Empty: r = WorksheetFunction.Average(v): P r
    r = Empty: r = WorksheetFunction.Count(v): P r
    Dim d(1 To 3) As Double, s(1 To 2) As String, b(1 To 2) As Boolean, k(1 To 2) As Date
    d(2) = 1.5: s(1) = "3": b(1) = True: k(1) = #1/1/2020#
    r = Empty: r = WorksheetFunction.Sum(d): P r
    r = Empty: r = WorksheetFunction.Count(d): P r
    r = Empty: r = WorksheetFunction.Sum(s): P r
    r = Empty: r = WorksheetFunction.CountA(s): P r
    r = Empty: r = WorksheetFunction.Sum(b): P r
    r = Empty: r = WorksheetFunction.Count(b): P r
    r = Empty: r = WorksheetFunction.Sum(k): P r
    r = Empty: r = WorksheetFunction.Count(k): P r
    r = Empty: r = WorksheetFunction.Sum(Nothing): P r
    r = Empty: r = Application.Sum(Null): P r
    r = Empty: r = Application.Sum("A1:A3"): P r
    r = Empty: r = Application.Sum("3", 4): P r
    GapsInArrays = Done()
End Function

Public Function FunctionsOfApplication() As String
    Dim r As Variant
    On Error Resume Next
    Dim v As Variant
    Begin
    v = Application.Round(Range("B2:B4"), 0)
    P Size(v)
    P v(2, 1)
    r = Empty: r = WorksheetFunction.Round(Range("B2:B4"), 0): P r
    r = Empty: r = WorksheetFunction.Round(Range("B3"), 0): P r
    r = Empty: r = TypeName(Application.Round(Range("B3"), 0)): P r
    r = Empty: r = Application.Round(Range("B3"), 0): P r
    v = Application.Round(Array(1.234, 5.678), 1)
    P Size(v)
    P v(2)
    v = Application.Round(Array(1.234), 1)
    P Size(v)
    r = Empty: r = TypeName(Application.Hex2Dec("FF")): P r
    r = Empty: r = TypeName(Application.Bin2Dec("11")): P r
    r = Empty: r = TypeName(Application.Match("cd", Range("A2:A5"), 0)): P r
    r = Empty: r = TypeName(Application.CountA(Range("A2:A5"))): P r
    r = Empty: r = TypeName(Application.IsError(Range("D9"))): P r
    r = Empty: r = Application.IsError(Range("D9")): P r
    r = Empty: r = Application.IfError(Application.VLookup("zz", Range("A2:C5"), 2, False), "none"): P r
    r = Empty: r = Application.CountIf(Array(1, 2), 1): P r
    r = Empty: r = Application.CountIf(Range("A2:A5"), "ab"): P r
    r = Empty: r = Application.SumIf(Range("A2:A5"), "ab", Range("B2:B5")): P r
    r = Empty: r = Application.Text(1234.5, "#,##0.00"): P r
    r = Empty: r = Application.Fixed(1234.567, 1): P r
    r = Empty: r = Application.Proper("the big name"): P r
    v = Application.Trim(Array(" a ", "b  c"))
    P Size(v)
    P v(2)
    r = Empty: r = Application.Fact(3, 4): P r
    r = Empty: r = Application.Fact(): P r
    r = Empty: r = Application.Rand(): P r
    r = Empty: r = Application.Now(): P r
    r = Empty: r = Application.Row(Range("B3")): P r
    r = Empty: r = Application.IsBlank(Range("Z1")): P r
    r = Empty: r = Application.Mod(5, 3): P r
    r = Empty: r = Application.Int(2.5): P r
    r = Empty: r = Application.Upper("a"): P r
    r = Empty: r = Application.Len("abc"): P r
    r = Empty: r = Application.Concatenate("a", "b"): P r
    r = Empty: r = Application.Sumproduct(Range("B2:B4"), Range("B2:B4")): P r
    r = Empty: r = Application.Countblank(Range("A1:C6")): P r
    r = Empty: r = Application.Large(Range("B2:B4"), Array(1, 2))(2): P r
    v = Application.Small(Range("B2:B4"), Array(1, 2, 3))
    P Size(v)
    r = Empty: r = Application.Large(Range("B2:B4"), 9): P r
    r = Empty: r = Application.Rept("ab", -1): P r
    r = Empty: r = Application.Power("x", 10): P r
    r = Empty: r = Application.Weekday("1.1.2020"): P r
    r = Empty: r = Application.Weekday(#1/1/2020#): P r
    r = Empty: r = Application.NetworkDays(#1/1/2020#, #1/31/2020#): P r
    r = Empty: r = Application.Max(): P r
    r = Empty: r = Application.Index(): P r
    FunctionsOfApplication = Done()
End Function

Public Function LookedUp() As String
    Dim r As Variant
    On Error Resume Next
    Dim v As Variant, w As Variant
    Begin
    r = Empty: r = Application.Match(#3/10/2020#, Range("C2:C5"), 0): P r
    r = Empty: r = Application.Match(CLng(#3/10/2020#), Range("C2:C5"), 0): P r
    r = Empty: r = Application.Match(CDbl(#3/10/2020#), Range("C2:C5"), 0): P r
    r = Empty: r = Application.VLookup(#3/10/2020#, Range("C2:C5"), 1, False): P r
    r = Empty: r = TypeName(Application.VLookup("cd", Range("A2:C5"), 3, False)): P r
    r = Empty: r = Application.VLookup("cd", Range("A2:C5"), Array(2, 3), False)(2): P r
    r = Empty: r = Application.VLookup("cd", Range("A2:C5").Value, 2, False): P r
    r = Empty: r = TypeName(WorksheetFunction.Lookup("cd", Range("A2:A4"), Range("C2:C4"))): P r
    r = Empty: r = TypeName(WorksheetFunction.XLookup("cd", Range("A2:A5"), Range("C2:C5"))): P r
    r = Empty: r = TypeName(Application.XLookup("cd", Range("A2:A5"), Range("C2:C5"))): P r
    r = Empty: r = TypeName(WorksheetFunction.Choose(1, Range("A2"), 2)): P r
    r = Empty: r = TypeName(Application.Choose(1, Range("A2:B3"), 2)): P r
    v = Range("A2:C5").Value
    w = Application.Index(v, 2, 0)
    P Size(w)
    P w(3)
    w = Application.Index(v, 0, 2)
    P Size(w)
    P w(3, 1)
    w = Application.Index(v, Evaluate("ROW(1:3)"), Array(1, 3))
    P Size(w)
    P w(2, 2)
    w = Application.Index(v, Array(1, 3), 2)
    P Size(w)
    P w(2)
    w = Application.Index(Range("A2:C5"), Array(1, 3), 2)
    P Size(w)
    w = WorksheetFunction.Index(v, 0, 0)
    P Size(w)
    r = Empty: r = WorksheetFunction.Index(v, 9, 1): P r
    r = Empty: r = Application.Index(v, 9, 1): P r
    r = Empty: r = Application.Index(v, 2, 2): P r
    r = Empty: r = Application.Sum(Application.Index(v, 0, 2)): P r
    r = Empty: r = Application.Match("ef", Application.Index(v, 0, 1), 0): P r
    r = Empty: r = Application.Match("cd", Array("ab", "cd"), 0): P r
    r = Empty: r = Application.Match("c*", Range("A2:A5"), 0): P r
    r = Empty: r = Application.Match(7, Range("B2:B4"), 1): P r
    r = Empty: r = Application.Lookup(2, Array(1, 2, 3), Array("a", "b", "c")): P r
    r = Empty: r = WorksheetFunction.Max(Application.Transpose(Range("B2:B4"))): P r
    r = Empty: r = Size(Application.Transpose("x")): P r
    r = Empty: r = Size(Application.Transpose(Array(1))): P r
    r = Empty: r = Size(Application.Transpose(Range("A2"))): P r
    r = Empty: r = Size(Application.Transpose(Range("A2:C2").Value)): P r
    LookedUp = Done()
End Function

Public Function AreasAndBooks() As String
    Dim r As Variant
    On Error Resume Next
    Dim u As Range, w As Workbook
    Begin
    Set u = Union(Range("B2"), Range("B4"))
    r = Empty: r = WorksheetFunction.Sum(u): P r
    r = Empty: r = WorksheetFunction.Large(u, 1): P r
    r = Empty: r = WorksheetFunction.Rank(5, u): P r
    r = Empty: r = WorksheetFunction.CountIf(u, 5): P r
    r = Empty: r = Application.CountIf(u, 5): P r
    r = Empty: r = WorksheetFunction.CountBlank(u): P r
    r = Empty: r = WorksheetFunction.Subtotal(9, Range("B2"), Range("B4")): P r
    r = Empty: r = Application.Index(u, 1, 1, 2): P r
    r = Empty: r = WorksheetFunction.Sum(Range("B:B")): P r
    r = Empty: r = WorksheetFunction.CountA(Columns(1)): P r
    r = Empty: r = WorksheetFunction.CountA(Sheet1.UsedRange): P r
    Set w = Workbooks.Add
    w.Sheets(1).Range("A1").Value = 100
    r = Empty: r = WorksheetFunction.Sum(w.Sheets(1).Range("A1"), Sheet1.Range("B2:B4")): P r
    r = Empty: r = WorksheetFunction.Sum(Sheet1.Range("B2:B4"), w.Sheets(1).Range("A1")): P r
    r = Empty: r = WorksheetFunction.SumIf(Sheet1.Range("A2:A4"), "ab", w.Sheets(1).Range("A1:A3")): P r
    r = Empty: r = WorksheetFunction.CountIf(w.Sheets(1).Range("A1:A3"), Sheet1.Range("B2")): P r
    r = Empty: r = TypeName(WorksheetFunction.Index(w.Sheets(1).Range("A1:A3"), 1)): P r
    w.Close False
    Application.Calculation = xlCalculationManual
    Sheet1.Range("E1").Formula = "=B2*2"
    Sheet1.Range("B2").Value = 50
    r = Empty: r = WorksheetFunction.Sum(Sheet1.Range("E1")): P r
    Application.Calculation = xlCalculationAutomatic
    r = Empty: r = WorksheetFunction.Sum(Sheet1.Range("E1")): P r
    AreasAndBooks = Done()
End Function

Public Function SomeMore() As String
    Dim r As Variant
    On Error Resume Next
    Begin
    r = Empty: r = WorksheetFunction.FilterXML("<a><b>1</b></a>", "//b"): P r
    r = Empty: r = Size(WorksheetFunction.FilterXML("<a><b>1</b><b>2</b></a>", "//b")): P r
    r = Empty: r = WorksheetFunction.FilterXML("<a>", "//b"): P r
    r = Empty: r = Size(WorksheetFunction.RandArray(2, 2)): P r
    r = Empty: r = WorksheetFunction.RandBetween(3, 3): P r
    r = Empty: r = TypeName(WorksheetFunction.Single(Range("B2"))): P r
    r = Empty: r = WorksheetFunction.Roman(4, 0): P r
    r = Empty: r = WorksheetFunction.Text(#1/2/2020#, "d.m.yyyy"): P r
    r = Empty: r = WorksheetFunction.Text(True, "0"): P r
    r = Empty: r = WorksheetFunction.Text("5", "0.0"): P r
    r = Empty: r = WorksheetFunction.Text(Range("B3"), "0.0"): P r
    r = Empty: r = WorksheetFunction.Trim(Range("A2")): P r
    r = Empty: r = WorksheetFunction.Substitute(Range("A2"), "a", "x"): P r
    r = Empty: r = WorksheetFunction.Find("b", Range("A2")): P r
    r = Empty: r = WorksheetFunction.Search("?b", "abc"): P r
    r = Empty: r = WorksheetFunction.And(Array(True, False)): P r
    r = Empty: r = WorksheetFunction.And(Range("A2")): P r
    r = Empty: r = WorksheetFunction.And("TRUE"): P r
    r = Empty: r = WorksheetFunction.And("WAHR"): P r
    r = Empty: r = WorksheetFunction.Sum("1,5"): P r
    r = Empty: r = WorksheetFunction.Sum("1.5"): P r
    r = Empty: r = WorksheetFunction.Sum("50%"): P r
    r = Empty: r = WorksheetFunction.NumberValue("1,5", ",", "."): P r
    r = Empty: r = WorksheetFunction.Days("2/1/2020", "1/1/2020"): P r
    r = Empty: r = WorksheetFunction.EDate("1/31/2020", 1): P r
    r = Empty: r = WorksheetFunction.Dollar(-5): P r
    r = Empty: r = WorksheetFunction.Fixed(5): P r
    r = Empty: r = WorksheetFunction.Rank_Avg(7.25, Range("B2:B4")): P r
    r = Empty: r = WorksheetFunction.Forecast_Linear(4, Array(1, 2, 3), Array(1, 2, 3)): P r
    r = Empty: r = WorksheetFunction.Aggregate(9, 6, Range("B2:B5")): P r
    r = Empty: r = WorksheetFunction.StDevP(1, 2, 3): P r
    r = Empty: r = WorksheetFunction.GeoMean(Array(1, 4)): P r
    r = Empty: r = WorksheetFunction.MMult(Array(1, 2), Application.Transpose(Array(3, 4)))(1): P r
    r = Empty: r = Size(WorksheetFunction.MMult(Array(1, 2), Application.Transpose(Array(3, 4)))): P r
    r = Empty: r = Size(WorksheetFunction.Unique(Array(1, 1, 2))): P r
    r = Empty: r = Size(WorksheetFunction.Unique(Array(1, 1, 2), True)): P r
    r = Empty: r = Size(WorksheetFunction.Sort(Array(3, 1, 2))): P r
    r = Empty: r = Size(WorksheetFunction.LinEst(Range("C2:C4"), Range("B2:B4"), True, True)): P r
    r = Empty: r = WorksheetFunction.Count(1, , 2): P r
    r = Empty: r = WorksheetFunction.CountA(1, , 2): P r
    r = Empty: r = WorksheetFunction.Round(Arg1:=2.55, Arg2:=1): P r
    r = Empty: r = WorksheetFunction.Round("2,55", 1): P r
    r = Empty: r = WorksheetFunction.RTD("no.such", "", "a"): P r
    SomeMore = Done()
End Function

Public Function DatesAsArguments() As String
    Dim r As Variant
    On Error Resume Next
    Dim v As Variant, d As Date
    Begin
    d = #1/2/2020#
    r = Empty: r = Application.T(d): P r
    r = Empty: r = Application.IsText(d): P r
    r = Empty: r = WorksheetFunction.IsText(d): P r
    r = Empty: r = WorksheetFunction.IsNumber(d): P r
    r = Empty: r = WorksheetFunction.Concat(d): P r
    r = Empty: r = WorksheetFunction.Concat(d, "x"): P r
    r = Empty: r = WorksheetFunction.Concat(#1/2/2020 10:30:15 AM#): P r
    r = Empty: r = WorksheetFunction.Concat(#10:30:15 PM#): P r
    r = Empty: r = WorksheetFunction.Concat(Array(d, "x")): P r
    r = Empty: r = WorksheetFunction.Concat(Array(#1/2/2020 10:30:15 AM#)): P r
    r = Empty: r = WorksheetFunction.Concat(1.5): P r
    r = Empty: r = WorksheetFunction.Concat(Array(1.5)): P r
    r = Empty: r = WorksheetFunction.Concat(True): P r
    r = Empty: r = WorksheetFunction.Concat(Array(True)): P r
    r = Empty: r = WorksheetFunction.Concat(CCur(1.5)): P r
    r = Empty: r = WorksheetFunction.Concat(Array(CCur(1.5))): P r
    r = Empty: r = WorksheetFunction.Concat(CSng(0.1)): P r
    r = Empty: r = WorksheetFunction.Concat(Array(CSng(0.1))): P r
    r = Empty: r = WorksheetFunction.Concat(CDec("1.25")): P r
    r = Empty: r = WorksheetFunction.Concat(Array(CDec(1.25))): P r
    r = Empty: r = WorksheetFunction.Sum(d): P r
    r = Empty: r = WorksheetFunction.Sum(Array(d)): P r
    r = Empty: r = WorksheetFunction.Max(d, 5): P r
    r = Empty: r = WorksheetFunction.Year(d): P r
    r = Empty: r = Application.Year(d): P r
    r = Empty: r = WorksheetFunction.Month(d): P r
    r = Empty: r = WorksheetFunction.EDate(d, 1): P r
    r = Empty: r = WorksheetFunction.EoMonth(d, 0): P r
    r = Empty: r = WorksheetFunction.WorkDay(d, 3): P r
    r = Empty: r = WorksheetFunction.Weekday(d, 2): P r
    r = Empty: r = WorksheetFunction.WeekNum(d): P r
    r = Empty: r = WorksheetFunction.YearFrac(d, #7/2/2020#): P r
    r = Empty: r = WorksheetFunction.Days360(d, #7/2/2020#): P r
    r = Empty: r = Application.Text(d, "yyyy"): P r
    r = Empty: r = WorksheetFunction.CountIf(Range("C2:C5"), d): P r
    r = Empty: r = WorksheetFunction.CountIf(Range("C2:C5"), #3/10/2020#): P r
    r = Empty: r = WorksheetFunction.CountIf(Range("C2:C5"), ">" & #3/10/2020#): P r
    r = Empty: r = WorksheetFunction.CountIf(Range("C2:C5"), ">" & CLng(#3/10/2020#)): P r
    r = Empty: r = WorksheetFunction.SumIfs(Range("B2:B4"), Range("C2:C4"), ">=" & 43900): P r
    v = Application.Transpose(Array(d, 1.5, True, "x", Empty))
    P Size(v)
    r = Empty: r = TypeName(v(1, 1)): P r
    r = Empty: r = v(1, 1): P r
    r = Empty: r = TypeName(v(3, 1)): P r
    r = Empty: r = TypeName(v(5, 1)): P r
    v = Application.Transpose(Array(CCur(1.5), CSng(0.1), CDec(2), CByte(3), CLng(4)))
    r = Empty: r = TypeName(v(1, 1)): P r
    r = Empty: r = v(2, 1): P r
    r = Empty: r = TypeName(v(3, 1)): P r
    r = Empty: r = TypeName(v(4, 1)): P r
    r = Empty: r = TypeName(v(5, 1)): P r
    v = Application.Transpose(Range("C2:C3").Value)
    r = Empty: r = TypeName(v(1)): P r
    v = Application.Transpose(Range("C2:C3"))
    r = Empty: r = TypeName(v(1)): P r
    r = Empty: r = WorksheetFunction.IsNumber(CCur(1.5)): P r
    r = Empty: r = WorksheetFunction.IsLogical(True): P r
    r = Empty: r = WorksheetFunction.IsLogical(Array(True)(0)): P r
    r = Empty: r = TypeName(WorksheetFunction.Max(CCur(1.5))): P r
    r = Empty: r = TypeName(WorksheetFunction.Count(1)): P r
    r = Empty: r = TypeName(WorksheetFunction.Day(d)): P r
    DatesAsArguments = Done()
End Function

Public Function LongOnes() As String
    Dim r As Variant
    On Error Resume Next
    Dim v() As Variant, i As Long, w As Variant
    r = Empty: r = Len(WorksheetFunction.Trim(String(300, "a"))): P r
    r = Empty: r = Len(WorksheetFunction.Concat(Array(String(300, "a")))): P r
    r = Empty: r = Len(Application.Transpose(Array(String(300, "a")))(1)): P r
    r = Empty: r = Application.Match(String(300, "a"), Array(String(300, "a")), 0): P r
    r = Empty: r = Len(WorksheetFunction.Rept("ab", 16383)): P r
    r = Empty: r = Len(WorksheetFunction.Rept("ab", 16384)): P r
    r = Empty: r = Len(WorksheetFunction.Trim(String(40000, "a"))): P r
    ReDim v(1 To 70000, 1 To 1)
    For i = 1 To 70000
        v(i, 1) = i
    Next
    r = Empty: r = WorksheetFunction.Sum(v): P r
    w = Empty
    w = Application.Transpose(v)
    P Size(w)
    w = Empty
    w = Application.Index(v, 0, 1)
    P Size(w)
    r = Empty: r = Application.Match(69999, v, 0): P r
    ReDim v(1 To 70000)
    v(69999) = "x"
    r = Empty: r = Application.Match("x", v, 0): P r
    r = Empty: r = WorksheetFunction.CountA(v): P r
    w = Empty
    w = Application.Transpose(v)
    P Size(w)
    LongOnes = Done()
End Function

Public Function FunctionsByName() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = TypeName(WorksheetFunction): P r
    r = Empty: r = TypeName(Application.WorksheetFunction): P r
    r = Empty: r = WorksheetFunction.Parent.Name: P r
    r = Empty: r = WorksheetFunction.Application.Name: P r
    r = Empty: r = WorksheetFunction.Creator: P r
    Dim o As Object
    Set o = WorksheetFunction
    r = Empty: r = o.Sum(1, 2): P r
    r = Empty: r = o.If(True, 1, 2): P r
    r = Empty: r = o.Abs(-1): P r
    r = Empty: r = o.Today(): P r
    r = Empty: r = o.Nonsense(1): P r
    r = Empty: r = CallByName(WorksheetFunction, "Sum", VbMethod, 1, 2): P r
    r = Empty: r = CallByName(Application, "Sum", VbMethod, 1, 2): P r
    Set o = Application
    r = Empty: r = o.If(True, 1, 2): P r
    r = Empty: r = o.Abs(-1): P r
    r = Empty: r = o.Exp(0): P r
    r = Empty: r = o.Today(): P r
    r = Empty: r = o.Offset(Sheet1.Range("A1"), 1, 1).Address: P r
    r = Empty: r = o.Nonsense(1): P r
    r = Empty: r = o.Norm_Dist(0, 0, 1, True): P r
    r = Empty: r = o.NormSDist(0): P r
    r = Empty: r = o.Median(1, 2, 9): P r
    r = Empty: r = o.StDev_S(1, 2, 3): P r
    r = Empty: r = o.Var_P(1, 2, 3): P r
    r = Empty: r = o.Ceiling_Math(2.5): P r
    r = Empty: r = o.TextJoin("-", True, Array("a", "b")): P r
    r = Empty: r = o.Filter(Array(1, 2, 3), Array(True, False, True))(2): P r
    r = Empty: r = o.Sequence(2)(2, 1): P r
    r = Empty: r = o.TextSplit("a-b", "-")(2): P r
    r = Empty: r = o.VStack(Array(1, 2), Array(3, 4))(2, 1): P r
    r = Empty: r = o.Lambda("x", 1): P r
    r = Empty: r = o.Let("x", 1, 2): P r
    r = Empty: r = o.IsOmitted(1): P r
    r = Empty: r = o.Cell("row", Sheet1.Range("A3")): P r
    r = Empty: r = o.Indirect("A1"): P r
    r = Empty: r = o.Info("system"): P r
    r = Empty: r = o.Hyperlink("a", "b"): P r
    r = Empty: r = o.GetPivotData("a", Sheet1.Range("A1")): P r
    r = Empty: r = o.True: P r
    r = Empty: r = o.False: P r
    r = Empty: r = o.NA(): P r
    r = Empty: r = o.Pi: P r
    r = Empty: r = o.Char(65): P r
    r = Empty: r = o.Code("A"): P r
    r = Empty: r = o.Date(2020, 1, 1): P r
    r = Empty: r = o.Time(1, 0, 0): P r
    r = Empty: r = o.DateValue("1/1/2020"): P r
    r = Empty: r = o.Sqrt(4): P r
    r = Empty: r = o.Sign(-3): P r
    r = Empty: r = o.Rows(Sheet1.Range("A1:A3")): P r
    r = Empty: r = o.Columns(2): P r
    r = Empty: r = o.Areas(Sheet1.Range("A1:A3")): P r
    r = Empty: r = o.Address(1, 2): P r
    r = Empty: r = o.Exact("a", "a"): P r
    r = Empty: r = o.ErrorType(CVErr(2042)): P r
    r = Empty: r = o.Error_Type(CVErr(2042)): P r
    r = Empty: r = o.N("a"): P r
    r = Empty: r = o.Type("a"): P r
    r = Empty: r = o.Not(True): P r
    r = Empty: r = o.Trunc(2.5): P r
    r = Empty: r = o.Sin(0): P r
    r = Empty: r = o.Atan2(1, 1): P r
    r = Empty: r = o.Npv(0.1, 1, 2): P r
    FunctionsByName = Done()
End Function

Public Function TypedArguments() As String
    Dim r As Variant
    On Error Resume Next
    Dim d As Date, v As Variant, o As Object
    Begin
    d = #1/2/2020#
    r = Empty: r = WorksheetFunction.Trim(5): P r
    r = Empty: r = WorksheetFunction.Trim(1.5): P r
    r = Empty: r = WorksheetFunction.Trim(True): P r
    r = Empty: r = WorksheetFunction.Trim(d): P r
    r = Empty: r = WorksheetFunction.Trim(#1/2/2020 10:30:15 AM#): P r
    r = Empty: r = WorksheetFunction.Trim(CCur(1.5)): P r
    r = Empty: r = WorksheetFunction.Trim(Empty): P r
    r = Empty: r = WorksheetFunction.Trim(Null): P r
    r = Empty: r = WorksheetFunction.Trim(Array("a", "b")): P r
    r = Empty: r = WorksheetFunction.Trim(Range("A2:A3")): P r
    r = Empty: r = WorksheetFunction.Trim(Range("B3")): P r
    r = Empty: r = WorksheetFunction.Trim(Range("C2")): P r
    r = Empty: r = WorksheetFunction.Trim(Range("D9")): P r
    r = Empty: r = WorksheetFunction.Trim(CVErr(2042)): P r
    v = 1.5
    r = Empty: r = WorksheetFunction.Trim(v): P r
    v = d
    r = Empty: r = WorksheetFunction.Trim(v): P r
    r = Empty: r = WorksheetFunction.Proper(1.5): P r
    r = Empty: r = WorksheetFunction.Substitute(1.5, ".", "x"): P r
    r = Empty: r = WorksheetFunction.Substitute(1.5, ",", "x"): P r
    r = Empty: r = WorksheetFunction.Concat(1.5, 1.5): P r
    r = Empty: r = WorksheetFunction.TextJoin(1.5, True, "a", 1.5, "b"): P r
    r = Empty: r = WorksheetFunction.Round(True, 0): P r
    r = Empty: r = WorksheetFunction.Round("x", 0): P r
    r = Empty: r = WorksheetFunction.Round("", 0): P r
    r = Empty: r = WorksheetFunction.Round("1.5", 0): P r
    r = Empty: r = WorksheetFunction.Round("1,5", 0): P r
    r = Empty: r = WorksheetFunction.Round(Empty, 0): P r
    r = Empty: r = WorksheetFunction.Round(Null, 0): P r
    r = Empty: r = WorksheetFunction.Round(d, 0): P r
    r = Empty: r = WorksheetFunction.Round("1/2/2020", 0): P r
    r = Empty: r = WorksheetFunction.Round("2.1.2020", 0): P r
    r = Empty: r = WorksheetFunction.Round("50%", 1): P r
    r = Empty: r = WorksheetFunction.Round(Range("A2"), 0): P r
    r = Empty: r = WorksheetFunction.Round(Range("Z1"), 0): P r
    r = Empty: r = WorksheetFunction.Round(Range("D9"), 0): P r
    r = Empty: r = WorksheetFunction.Round(CVErr(2042), 0): P r
    r = Empty: r = WorksheetFunction.Round(Array(1.5), 0): P r
    r = Empty: r = WorksheetFunction.Round(1.5, "0"): P r
    r = Empty: r = WorksheetFunction.Round(CDec(2.55), 1): P r
    r = Empty: r = WorksheetFunction.Round(CSng(2.55), 1): P r
    r = Empty: r = WorksheetFunction.Norm_Dist(0, 0, 1, "TRUE"): P r
    r = Empty: r = WorksheetFunction.Norm_Dist(0, 0, 1, "True"): P r
    r = Empty: r = WorksheetFunction.Norm_Dist(0, 0, 1, "Wahr"): P r
    r = Empty: r = WorksheetFunction.Norm_Dist(0, 0, 1, 1): P r
    r = Empty: r = WorksheetFunction.Norm_Dist(0, 0, 1, "x"): P r
    r = Empty: r = WorksheetFunction.TextJoin("-", "x", "a"): P r
    r = Empty: r = WorksheetFunction.CountIf(Range("A2:A5").Value, "ab"): P r
    r = Empty: r = WorksheetFunction.CountIf(Nothing, "ab"): P r
    r = Empty: r = WorksheetFunction.CountIf(Empty, "ab"): P r
    r = Empty: r = WorksheetFunction.SumIf(Range("A2:A5"), "ab", Array(1, 2, 3, 4)): P r
    r = Empty: r = WorksheetFunction.Rank(7.25, Array(1, 7.25)): P r
    r = Empty: r = WorksheetFunction.Sum(Sheet1): P r
    r = Empty: r = WorksheetFunction.Sum(Application): P r
    r = Empty: r = Application.Round("1.5", 0): P r
    r = Empty: r = Application.Round("1,5", 0): P r
    r = Empty: r = Application.Round("50%", 1): P r
    r = Empty: r = Application.Round("x", 0): P r
    r = Empty: r = Application.Round(Null, 0): P r
    r = Empty: r = Application.Round(Empty, 0): P r
    r = Empty: r = Application.Round(Nothing, 0): P r
    r = Empty: r = Application.Round(Range("D9"), 0): P r
    r = Empty: r = Application.Trim(1.5): P r
    r = Empty: r = Application.Trim(True): P r
    r = Empty: r = Application.Trim(d): P r
    r = Empty: r = Application.Trim(CVErr(2042)): P r
    r = Empty: r = Application.Norm_Dist(0, 0, 1, "TRUE"): P r
    r = Empty: r = Application.Norm_Dist(0, 0, 1, "Wahr"): P r
    Set o = WorksheetFunction
    r = Empty: r = o.Trim(1.5): P r
    r = Empty: r = o.Trim(d): P r
    r = Empty: r = o.Round("1.5", 0): P r
    r = Empty: r = o.Round("1,5", 0): P r
    r = Empty: r = o.Round("x", 0): P r
    r = Empty: r = o.Round(Array(1.5, 2.5), 0)(1): P r
    r = Empty: r = o.CountIf(Array(1, 2), 1): P r
    r = Empty: r = o.Norm_Dist(0, 0, 1, "TRUE"): P r
    r = Empty: r = o.Norm_Dist(0, 0, 1, "Wahr"): P r
    r = Empty: r = TypeName(o.Hex2Dec("FF")): P r
    r = Empty: r = TypeName(o.Count(1)): P r
    r = Empty: r = o.Fact(-1): P r
    TypedArguments = Done()
End Function

Public Function OddOnes() As String
    Dim r As Variant
    On Error Resume Next
    Begin
    r = Empty: r = WorksheetFunction.Mode(Array(1, 2, 2, 3)): P r
    r = Empty: r = WorksheetFunction.Mode(1, 2, 2, 3): P r
    r = Empty: r = WorksheetFunction.Mode_Sngl(1, 2, 2, 3): P r
    r = Empty: r = WorksheetFunction.Mode_Sngl(Array(1, 2), Array(2, 3)): P r
    r = Empty: r = Size(WorksheetFunction.Mode_Mult(Array(1, 1, 2, 2))): P r
    r = Empty: r = Size(WorksheetFunction.Mode_Mult(1, 1, 2, 2)): P r
    r = Empty: r = Size(WorksheetFunction.Mode_Mult(Array(1, 1, 2))): P r
    r = Empty: r = Application.Mode(1, 2, 2, 3): P r
    r = Empty: r = Application.Mode(1, 2, 3): P r
    r = Empty: r = WorksheetFunction.Median(1, 2, 9): P r
    r = Empty: r = WorksheetFunction.Large(5, 1): P r
    r = Empty: r = WorksheetFunction.Small("5", 1): P r
    r = Empty: r = WorksheetFunction.Rank(1, Range("B2:B4"), "x"): P r
    r = Empty: r = WorksheetFunction.SumXMY2(1, 3): P r
    r = Empty: r = WorksheetFunction.Correl(Array(1, 2, 3), Array(1, 2)): P r
    r = Empty: r = WorksheetFunction.Frequency(5, 6)(1, 1): P r
    r = Empty: r = Size(WorksheetFunction.Frequency(5, 6)): P r
    r = Empty: r = WorksheetFunction.Lookup(2, 2): P r
    r = Empty: r = WorksheetFunction.Match(2, 2, 0): P r
    r = Empty: r = WorksheetFunction.Match(2, 2): P r
    r = Empty: r = WorksheetFunction.VLookup(2, 2, 1, False): P r
    r = Empty: r = WorksheetFunction.Index(5, 1): P r
    r = Empty: r = WorksheetFunction.Index("x", 1, 1): P r
    r = Empty: r = WorksheetFunction.Transpose(5): P r
    r = Empty: r = WorksheetFunction.SumProduct(5, 6): P r
    r = Empty: r = WorksheetFunction.Irr(5): P r
    r = Empty: r = WorksheetFunction.Npv(0.1, Array(100, 200)): P r
    r = Empty: r = WorksheetFunction.Unique(5): P r
    r = Empty: r = WorksheetFunction.Sort("x"): P r
    r = Empty: r = WorksheetFunction.Filter(5, True): P r
    r = Empty: r = WorksheetFunction.Filter(Array(1, 2), Array(False, False), "none"): P r
    r = Empty: r = WorksheetFunction.Filter(Array(1, 2), Array(False, False)): P r
    r = Empty: r = WorksheetFunction.XLookup(1, 1, 5): P r
    r = Empty: r = WorksheetFunction.Rate(10, -100, 800): P r
    r = Empty: r = WorksheetFunction.IfError(Array(1, CVErr(2042)), 7)(2): P r
    r = Empty: r = WorksheetFunction.IfError("a", "b"): P r
    r = Empty: r = WorksheetFunction.IfNa(CVErr(2042), "b"): P r
    r = Empty: r = WorksheetFunction.Choose(3, "a", "b"): P r
    r = Empty: r = WorksheetFunction.Choose(Array(1, 2), "a", "b")(2): P r
    r = Empty: r = WorksheetFunction.Subtotal(9, Range("B2:B4"), Range("C2")): P r
    r = Empty: r = WorksheetFunction.Subtotal(99, Range("B2:B4")): P r
    r = Empty: r = WorksheetFunction.Text(43831, "[$-409]mmm"): P r
    r = Empty: r = WorksheetFunction.Text(43831, "[$-407]mmm"): P r
    r = Empty: r = WorksheetFunction.Text(43831, "General"): P r
    r = Empty: r = WorksheetFunction.Text(1.5, "Standard"): P r
    r = Empty: r = WorksheetFunction.Bin2Dec("1010") + 1: P r
    r = Empty: r = WorksheetFunction.Bin2Dec(1010): P r
    r = Empty: r = WorksheetFunction.Dec2Hex(-1): P r
    r = Empty: r = WorksheetFunction.ImSum(1, 2): P r
    r = Empty: r = WorksheetFunction.ImSum("1+2i", Array("1", "2i")): P r
    r = Empty: r = WorksheetFunction.WebService("x"): P r
    r = Empty: r = WorksheetFunction.FieldValue(5, "x"): P r
    r = Empty: r = WorksheetFunction.StockHistory("x", 43831): P r
    r = Empty: r = WorksheetFunction.ThaiDigit("12"): P r
    r = Empty: r = WorksheetFunction.ThaiDayOfWeek(43831): P r
    r = Empty: r = WorksheetFunction.ThaiMonthOfYear(43831): P r
    r = Empty: r = WorksheetFunction.ThaiNumSound(12): P r
    r = Empty: r = WorksheetFunction.ThaiNumString(12): P r
    r = Empty: r = WorksheetFunction.ThaiStringLength("ab"): P r
    r = Empty: r = WorksheetFunction.IsThaiDigit("1"): P r
    r = Empty: r = WorksheetFunction.RoundBahtDown(12.3): P r
    r = Empty: r = WorksheetFunction.RoundBahtUp(12.3): P r
    r = Empty: r = WorksheetFunction.ThaiYear(43831): P r
    r = Empty: r = WorksheetFunction.Dummy19(1): P r
    r = Empty: r = WorksheetFunction.Dummy21(1, 2): P r
    r = Empty: r = WorksheetFunction.Munit(1): P r
    r = Empty: r = Size(WorksheetFunction.Munit(1)): P r
    r = Empty: r = Size(WorksheetFunction.Unique(Array(1, 1))): P r
    r = Empty: r = Size(WorksheetFunction.Sort(Array(5))): P r
    r = Empty: r = Size(WorksheetFunction.Filter(Array(1, 2), Array(False, True))): P r
    r = Empty: r = Size(WorksheetFunction.Sequence(1, 1)): P r
    r = Empty: r = Size(WorksheetFunction.RandArray()): P r
    r = Empty: r = Size(WorksheetFunction.MMult(Array(2), Array(3))): P r
    r = Empty: r = Size(WorksheetFunction.LinEst(Array(1, 2), Array(1, 2))): P r
    r = Empty: r = Size(WorksheetFunction.Trend(Array(1, 2), Array(1, 2), 3)): P r
    r = Empty: r = Size(WorksheetFunction.XLookup(1, Array(1, 2), Array(5, 6))): P r
    r = Empty: r = Size(WorksheetFunction.Single(Array(5, 6))): P r
    OddOnes = Done()
End Function

Public Function WholeNumbers() As String
    Dim r As Variant
    On Error Resume Next
    Dim i As Integer, l As Long, b As Byte, s As Single, c As Currency, n As Variant
    i = 5: l = 6: b = 7: s = 1.5: c = 2.5
    r = Empty: r = TypeName(WorksheetFunction.Index(i, 1)): P r
    r = Empty: r = TypeName(WorksheetFunction.Index(l, 1)): P r
    r = Empty: r = TypeName(WorksheetFunction.Index(b, 1)): P r
    r = Empty: r = TypeName(WorksheetFunction.Index(s, 1)): P r
    r = Empty: r = TypeName(WorksheetFunction.Index(c, 1)): P r
    r = Empty: r = TypeName(WorksheetFunction.Index(5#, 1)): P r
    r = Empty: r = TypeName(WorksheetFunction.Index(100000, 1)): P r
    r = Empty: r = TypeName(WorksheetFunction.Index(Array(5, 6), 1)): P r
    r = Empty: r = TypeName(WorksheetFunction.Unique(l)(1)): P r
    r = Empty: r = TypeName(WorksheetFunction.IfError(5, 6)): P r
    r = Empty: r = TypeName(WorksheetFunction.IfError(100000, 6)): P r
    r = Empty: r = TypeName(WorksheetFunction.IfNa(l, 6)): P r
    r = Empty: r = TypeName(WorksheetFunction.Choose(1, 5, 6)): P r
    r = Empty: r = TypeName(WorksheetFunction.XLookup(1, 1, 5)): P r
    r = Empty: r = TypeName(WorksheetFunction.XLookup(2, Array(1, 2), Array(5, 6))): P r
    r = Empty: r = TypeName(WorksheetFunction.Lookup(1, Array(1, 2), Array(5, 6))): P r
    r = Empty: r = TypeName(WorksheetFunction.Max(5, 6)): P r
    r = Empty: r = TypeName(WorksheetFunction.Single(5)): P r
    r = Empty: r = TypeName(Application.IfError(5, 6)): P r
    r = Empty: r = WorksheetFunction.SumProduct(5#, 6#): P r
    r = Empty: r = WorksheetFunction.SumProduct(l, l): P r
    r = Empty: r = WorksheetFunction.SumProduct(s, s): P r
    r = Empty: r = WorksheetFunction.SumProduct(Array(5), Array(6)): P r
    r = Empty: r = WorksheetFunction.Mode(1#, 2#, 2#, 3#): P r
    r = Empty: r = WorksheetFunction.Mode_Mult(1#, 2#, 2#)(1): P r
    r = Empty: r = WorksheetFunction.Frequency(5#, 6#)(1, 1): P r
    r = Empty: r = WorksheetFunction.SumXMY2(1#, 3#): P r
    r = Empty: r = WorksheetFunction.Match(2#, 2#, 0): P r
    r = Empty: r = WorksheetFunction.Lookup(2#, 2#): P r
    r = Empty: r = WorksheetFunction.VLookup(2#, 2#, 1, False): P r
    r = Empty: r = WorksheetFunction.Trend(Array(1, 2), Array(1, 2), 3#): P r
    r = Empty: r = WorksheetFunction.Trend(Array(1, 2), Array(1, 2), 3): P r
    r = Empty: r = WorksheetFunction.Forecast(3, Array(1, 2), Array(1, 2)): P r
    r = Empty: r = WorksheetFunction.Median(5, 6): P r
    r = Empty: r = WorksheetFunction.StDev(5, 7): P r
    r = Empty: r = WorksheetFunction.Skew(1, 2, 5): P r
    r = Empty: r = WorksheetFunction.Kurt(1, 2, 5, 9): P r
    r = Empty: r = WorksheetFunction.AveDev(1, 2, 5): P r
    r = Empty: r = WorksheetFunction.DevSq(1, 2, 5): P r
    r = Empty: r = WorksheetFunction.GeoMean(1, 4): P r
    r = Empty: r = WorksheetFunction.HarMean(1, 4): P r
    r = Empty: r = WorksheetFunction.TrimMean(5, 0.2): P r
    r = Empty: r = WorksheetFunction.Percentile(5, 0.5): P r
    r = Empty: r = WorksheetFunction.PercentRank(5, 5): P r
    r = Empty: r = WorksheetFunction.Irr(Array(-1, 2), 1): P r
    r = Empty: r = WorksheetFunction.MMult(2, 3): P r
    r = Empty: r = WorksheetFunction.MMult(2#, 3#): P r
    r = Empty: r = WorksheetFunction.MDeterm(2): P r
    r = Empty: r = WorksheetFunction.MDeterm(2#): P r
    r = Empty: r = WorksheetFunction.ZTest(Array(1, 2, 3), 2): P r
    r = Empty: r = WorksheetFunction.Prob(1, 1, 1): P r
    r = Empty: r = WorksheetFunction.Prob(1#, 1#, 1#): P r
    r = Empty: r = WorksheetFunction.Slope(1, 1): P r
    r = Empty: r = WorksheetFunction.CountA(5): P r
    r = Empty: r = WorksheetFunction.Count(5): P r
    r = Empty: r = WorksheetFunction.SeriesSum(1, 0, 1, 5): P r
    r = Empty: r = WorksheetFunction.And(5): P r
    r = Empty: r = WorksheetFunction.Xirr(Array(-1, 2), Array(1, 400)): P r
    r = Empty: r = WorksheetFunction.LinEst(Array(1, 2), 1): P r
    WholeNumbers = Done()
End Function

Public Function MoreArguments() As String
    Dim r As Variant
    On Error Resume Next
    Dim t(1, 1, 1) As Double, u() As Double, w(1 To 2, 1 To 2) As Variant, o As Object, d As Date
    Begin
    d = #1/2/2020 10:30:00 AM#
    r = Empty: r = WorksheetFunction.Sum(Array(Range("B2"), 1)): P r
    r = Empty: r = WorksheetFunction.Sum(Array(Nothing, 1)): P r
    r = Empty: r = WorksheetFunction.Sum(t): P r
    r = Empty: r = WorksheetFunction.Sum(u): P r
    r = Empty: r = WorksheetFunction.Sum(Array(Array(1, 2), Array(3))): P r
    r = Empty: r = Application.Index(Array(Array(1, 2), Array(3)), 2, 2): P r
    r = Empty: r = WorksheetFunction.Sum(Array(Array(1, 2), 3)): P r
    r = Empty: r = WorksheetFunction.Sum(Array(3, Array(1, 2))): P r
    r = Empty: r = WorksheetFunction.Sum(Array(Array(Array(1)))): P r
    w(1, 1) = Array(1, 2): w(2, 2) = 5
    r = Empty: r = WorksheetFunction.Sum(w): P r
    r = Empty: r = WorksheetFunction.Concat(CCur(1.2345)): P r
    r = Empty: r = WorksheetFunction.Concat(CCur(1234567.891)): P r
    r = Empty: r = WorksheetFunction.Concat(CCur(-1.5)): P r
    r = Empty: r = WorksheetFunction.Concat(Array(CCur(1234567.891))): P r
    r = Empty: r = WorksheetFunction.Concat(Array(CCur(-1.5))): P r
    r = Empty: r = WorksheetFunction.Sum(CCur(1.2345), 0): P r
    r = Empty: r = WorksheetFunction.Concat(#12/31/1899#): P r
    r = Empty: r = WorksheetFunction.Concat(#12/30/1899#): P r
    r = Empty: r = WorksheetFunction.Concat(#1/1/1850#): P r
    r = Empty: r = WorksheetFunction.Concat(#1/2/1905 6:00:00 AM#): P r
    r = Empty: r = WorksheetFunction.Concat(Array(#10:30:15 PM#)): P r
    r = Empty: r = WorksheetFunction.Concat(Array(#1/1/1850#)): P r
    r = Empty: r = WorksheetFunction.Sum(#1/1/1850#): P r
    r = Empty: r = WorksheetFunction.Concat(1E+20): P r
    r = Empty: r = WorksheetFunction.Concat(1.23456789012345E-07): P r
    r = Empty: r = WorksheetFunction.Concat(1 / 3): P r
    r = Empty: r = WorksheetFunction.Concat(Array(1 / 3)): P r
    r = Empty: r = TypeName(Application.Index(Array(Empty, 1), 1)): P r
    r = Empty: r = TypeName(Application.VLookup("ab", Range("A2:D5"), 4, False)): P r
    r = Empty: r = TypeName(Application.HLookup("Name", Range("A1:C9"), 9, False)): P r
    r = Empty: r = TypeName(Application.Index(Range("A2:D5").Value, 1, 4)): P r
    r = Empty: r = TypeName(Application.Lookup(1, Array(1, 2), Array(Empty, Empty))): P r
    r = Empty: r = TypeName(Application.Choose(1, Empty)): P r
    r = Empty: r = TypeName(Application.IfError(Range("Z1"), 1)): P r
    r = Empty: r = TypeName(Application.IfError(Range("B2"), 1)): P r
    r = Empty: r = TypeName(Application.IfError(Range("B2:B3"), 1)): P r
    r = Empty: r = TypeName(WorksheetFunction.IfError(Empty, 1)): P r
    r = Empty: r = WorksheetFunction.CountIf(Range("A2:A5"), Array("ab", "cd")): P r
    r = Empty: r = Application.CountIf(Range("A2:A5"), Array("ab", "cd"))(2): P r
    r = Empty: r = WorksheetFunction.SumIf(Range("A2:A5"), Array("ab"), Range("B2:B5")): P r
    r = Empty: r = WorksheetFunction.Large(Range("B2:B4"), Array(1, 2)): P r
    r = Empty: r = WorksheetFunction.VLookup(Array("ab", "cd"), Range("A2:C5"), 2, False)(2): P r
    r = Empty: r = WorksheetFunction.VLookup(Array("ab", "zz"), Range("A2:C5"), 2, False)(2): P r
    r = Empty: r = WorksheetFunction.Match(Array("ab", "cd"), Range("A2:A5"), 0): P r
    r = Empty: r = Application.Match(Array("ab", "cd"), Range("A2:A5"), 0)(2): P r
    r = Empty: r = Application.Sum(Array(1, 2), , 3): P r
    r = Empty: r = Application.Sum(Null, 1): P r
    r = Empty: r = Application.Sum(1, Null): P r
    r = Empty: r = WorksheetFunction.Sum(""): P r
    r = Empty: r = WorksheetFunction.Sum(" 1 "): P r
    r = Empty: r = WorksheetFunction.Average(Empty): P r
    r = Empty: r = WorksheetFunction.Average(Empty, 4): P r
    r = Empty: r = WorksheetFunction.Max(Empty): P r
    r = Empty: r = WorksheetFunction.Max(Empty, -4): P r
    r = Empty: r = WorksheetFunction.Count(Empty): P r
    r = Empty: r = WorksheetFunction.Count(True, "x", "5", d): P r
    r = Empty: r = WorksheetFunction.And(Empty): P r
    r = Empty: r = WorksheetFunction.And(Null, True): P r
    r = Empty: r = WorksheetFunction.Or(Range("Z1"), Range("Z2")): P r
    r = Empty: r = WorksheetFunction.Text(Empty, "0"): P r
    r = Empty: r = WorksheetFunction.Text(Null, "0"): P r
    r = Empty: r = WorksheetFunction.Text("", "0"): P r
    r = Empty: r = WorksheetFunction.Text(d, "dd/mm/yyyy hh:mm"): P r
    r = Empty: r = Application.Substitute(Array("ab", "cb"), "b", "x")(2): P r
    r = Empty: r = Application.Text(Array(1, 2), "0.0")(2): P r
    r = Empty: r = WorksheetFunction.Sum(Range("B2:B4"), Range("B2:B4").Value): P r
    r = Empty: r = WorksheetFunction.Sum(Range("B2:B4").Rows(1)): P r
    r = Empty: r = WorksheetFunction.Sum(Selection): P r
    r = Empty: r = WorksheetFunction.Sum(ActiveCell): P r
    r = Empty: r = WorksheetFunction.Sum([B2:B4]): P r
    r = Empty: r = WorksheetFunction.Sum([{1,2,3}]): P r
    r = Empty: r = WorksheetFunction.Sum(Evaluate("B2:B4*2")): P r
    Set o = Range("B2:B4")
    r = Empty: r = WorksheetFunction.Sum(o): P r
    r = Empty: r = WorksheetFunction.Max(Range("B2:B4"), 100): P r
    r = Empty: r = WorksheetFunction.CountIf(o, "<" & 10): P r
    r = Empty: r = WorksheetFunction.CountIf(o, "<" & 7.5): P r
    r = Empty: r = WorksheetFunction.CountIf(o, "<7.5"): P r
    r = Empty: r = WorksheetFunction.CountIf(o, "7,25"): P r
    r = Empty: r = WorksheetFunction.CountIf(o, "7.25"): P r
    r = Empty: r = WorksheetFunction.SumIf(o, "<>" & "", o): P r
    r = Empty: r = WorksheetFunction.AverageIfs(o, o, ">5", o, "<" & 11): P r
    r = Empty: r = WorksheetFunction.RandBetween(1, 1) + WorksheetFunction.Pi: P r
    Range("Z1").Value = "TRUE": Range("Z2").Value = True
    r = Empty: r = WorksheetFunction.CountIf(Range("Z1:Z2"), True): P r
    r = Empty: r = WorksheetFunction.CountIf(Range("Z1:Z2"), "TRUE"): P r
    r = Empty: r = WorksheetFunction.CountIf(Range("Z1:Z2"), "WAHR"): P r
    MoreArguments = Done()
End Function
