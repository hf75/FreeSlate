' Functions of worksheets called from programs, by WorksheetFunction and by Application.
'== Module1
Option Explicit

Private Sub Begin()
    Sheet1.Activate
    Sheet1.Cells.Clear
    Range("A1:C1").Value = Array("Name", "Amount", "Day")
    Range("A2:C2").Value = Array("ab", 5, 43831)
    Range("A3:C3").Value = Array("cd", 7, 43900)
    Range("A4:C4").Value = Array("ab", 11, 43950)
    Range("A5:C5").Value = Array("ef", "x", 44000)
    Range("E1").Value = "Name"
    Range("E2").Value = "ab"
    Range("D9").Formula = "=NA()"
    Range("D10").Formula = "=1/0"
End Sub

Public Function Statistics() As String
    Dim r As Variant
    On Error Resume Next
    Begin
    r = Empty: r = WorksheetFunction.Sum(Range("B2:B4")): P r
    r = Empty: r = WorksheetFunction.Sum(Range("B2:B5")): P r
    r = Empty: r = WorksheetFunction.Sum(1, 2, Range("B2"), Array(1, 2), "3"): P r
    r = Empty: r = WorksheetFunction.Sum(1, "x"): P r
    r = Empty: r = WorksheetFunction.Sum(True, 1): P r
    r = Empty: r = WorksheetFunction.Average(Range("B2:B5")): P r
    r = Empty: r = WorksheetFunction.Average(Range("A2:A3")): P r
    r = Empty: r = WorksheetFunction.Max(Range("B2:B5")): P r
    r = Empty: r = WorksheetFunction.Max(Array(3, 9, 4)): P r
    r = Empty: r = WorksheetFunction.Min(3, 2, 4): P r
    r = Empty: r = WorksheetFunction.Count(Range("A1:C5")): P r
    r = Empty: r = WorksheetFunction.CountA(Range("A1:C5")): P r
    r = Empty: r = WorksheetFunction.CountBlank(Range("A1:C6")): P r
    r = Empty: r = WorksheetFunction.Median(Range("B2:B4")): P r
    r = Empty: r = WorksheetFunction.Mode(1, 2, 2, 3): P r
    r = Empty: r = WorksheetFunction.Mode(1, 2, 3): P r
    r = Empty: r = WorksheetFunction.StDev(Range("B2:B4")): P r
    r = Empty: r = WorksheetFunction.Var(1, 2, 3, 4): P r
    r = Empty: r = WorksheetFunction.Large(Range("B2:B4"), 2): P r
    r = Empty: r = WorksheetFunction.Large(Range("B2:B4"), 9): P r
    r = Empty: r = WorksheetFunction.Small(Array(5, 3, 8), 1): P r
    r = Empty: r = WorksheetFunction.Rank(7, Range("B2:B4")): P r
    r = Empty: r = WorksheetFunction.Rank(8, Range("B2:B4")): P r
    r = Empty: r = WorksheetFunction.Percentile(Range("B2:B4"), 0.5): P r
    r = Empty: r = WorksheetFunction.Quartile(Array(1, 2, 3, 4), 1): P r
    r = Empty: r = WorksheetFunction.Correl(Range("B2:B4"), Range("C2:C4")): P r
    r = Empty: r = WorksheetFunction.Slope(Range("B2:B4"), Range("C2:C4")): P r
    r = Empty: r = WorksheetFunction.NormSDist(1): P r
    r = Empty: r = WorksheetFunction.NormSInv(0.975): P r
    r = Empty: r = WorksheetFunction.Norm_Dist(1, 0, 1, True): P r
    r = Empty: r = WorksheetFunction.T_Inv_2T(0.05, 10): P r
    r = Empty: r = WorksheetFunction.StDev_S(1, 2, 4): P r
    r = Empty: r = WorksheetFunction.Var_P(1, 2, 4): P r
    r = Empty: r = WorksheetFunction.Skew_p(1, 2, 4): P r
    r = Empty: r = WorksheetFunction.Sum(Range("D9"), 1): P r
    r = Empty: r = WorksheetFunction.Sum(Empty): P r
    r = Empty: r = WorksheetFunction.Sum(Null): P r
    r = Empty: r = WorksheetFunction.Sum(CDate("1.1.2020")): P r
    r = Empty: r = WorksheetFunction.Sum(CCur(1.5), CDec(2.5), 3&, 4!): P r
    Statistics = Done()
End Function

Public Function Conditions() As String
    Dim r As Variant
    On Error Resume Next
    Begin
    r = Empty: r = WorksheetFunction.SumIf(Range("A2:A5"), "ab", Range("B2:B5")): P r
    r = Empty: r = WorksheetFunction.SumIf(Range("B2:B5"), ">5"): P r
    r = Empty: r = WorksheetFunction.CountIf(Range("A2:A5"), "ab"): P r
    r = Empty: r = WorksheetFunction.CountIf(Range("A2:A5"), "a*"): P r
    r = Empty: r = WorksheetFunction.CountIf(Range("B2:B5"), 7): P r
    r = Empty: r = WorksheetFunction.CountIfs(Range("A2:A5"), "ab", Range("B2:B5"), ">5"): P r
    r = Empty: r = WorksheetFunction.SumIfs(Range("B2:B5"), Range("A2:A5"), "ab"): P r
    r = Empty: r = WorksheetFunction.AverageIf(Range("A2:A5"), "ab", Range("B2:B5")): P r
    r = Empty: r = WorksheetFunction.AverageIf(Range("A2:A5"), "none", Range("B2:B5")): P r
    r = Empty: r = WorksheetFunction.MaxIfs(Range("B2:B5"), Range("A2:A5"), "ab"): P r
    r = Empty: r = WorksheetFunction.SumProduct(Range("B2:B4"), Range("B2:B4")): P r
    r = Empty: r = WorksheetFunction.SumProduct(Array(1, 2), Array(3, 4)): P r
    r = Empty: r = WorksheetFunction.Subtotal(9, Range("B2:B4")): P r
    r = Empty: r = WorksheetFunction.Aggregate(14, 6, Range("B2:B4"), 1): P r
    r = Empty: r = WorksheetFunction.DSum(Range("A1:C5"), "Amount", Range("E1:E2")): P r
    r = Empty: r = WorksheetFunction.DGet(Range("A1:C5"), 2, Range("E1:E2")): P r
    r = Empty: r = WorksheetFunction.DCount(Range("A1:C5"), 2, Range("E1:E2")): P r
    r = Empty: r = WorksheetFunction.And(True, Range("B2").Value > 4): P r
    r = Empty: r = WorksheetFunction.Or(False, 0): P r
    r = Empty: r = WorksheetFunction.Xor(True, True): P r
    r = Empty: r = WorksheetFunction.IsError(Range("D9")): P r
    r = Empty: r = WorksheetFunction.IsNA(Range("D9")): P r
    r = Empty: r = WorksheetFunction.IsNA(CVErr(xlErrNA)): P r
    r = Empty: r = WorksheetFunction.IsNumber(Range("B2")): P r
    r = Empty: r = WorksheetFunction.IsNumber("5"): P r
    r = Empty: r = WorksheetFunction.IsText(Range("A2")): P r
    r = Empty: r = WorksheetFunction.IsLogical(True): P r
    r = Empty: r = WorksheetFunction.IsEven(4): P r
    r = Empty: r = WorksheetFunction.IfError(Range("D9"), "none"): P r
    r = Empty: r = WorksheetFunction.IfError(CVErr(xlErrDiv0), 0): P r
    r = Empty: r = WorksheetFunction.IfNa(Range("D9"), 1): P r
    r = Empty: r = WorksheetFunction.IsFormula(Range("D9")): P r
    Conditions = Done()
End Function

Public Function Lookups() As String
    Dim r As Variant
    On Error Resume Next
    Begin
    r = Empty: r = WorksheetFunction.VLookup("cd", Range("A2:C5"), 2, False): P r
    r = Empty: r = WorksheetFunction.VLookup("zz", Range("A2:C5"), 2, False): P r
    r = Empty: r = WorksheetFunction.VLookup("cd", Range("A2:C5"), 9, False): P r
    r = Empty: r = WorksheetFunction.VLookup("ef", Range("A2:C5"), 2, False): P r
    r = Empty: r = WorksheetFunction.HLookup("Amount", Range("A1:C5"), 3, False): P r
    r = Empty: r = WorksheetFunction.Match("cd", Range("A2:A5"), 0): P r
    r = Empty: r = WorksheetFunction.Match("zz", Range("A2:A5"), 0): P r
    r = Empty: r = WorksheetFunction.Match(6, Range("B2:B4")): P r
    r = Empty: r = WorksheetFunction.Match(2, Array(1, 2, 3), 0): P r
    r = Empty: r = WorksheetFunction.Index(Range("A2:C5"), 2, 3): P r
    r = Empty: r = TypeName(WorksheetFunction.Index(Range("A2:C5"), 2, 3)): P r
    r = Empty: r = WorksheetFunction.Index(Range("A2:C5"), 0, 1)(2, 1): P r
    r = Empty: r = UBound(WorksheetFunction.Index(Array(1, 2, 3), 1, 0)): P r
    r = Empty: r = WorksheetFunction.Index(Array(5, 6, 7), 2): P r
    r = Empty: r = WorksheetFunction.Index(Range("A2:C5"), 9, 9): P r
    r = Empty: r = WorksheetFunction.Lookup("cd", Range("A2:A4"), Range("B2:B4")): P r
    r = Empty: r = WorksheetFunction.Choose(2, "a", "b"): P r
    r = Empty: r = WorksheetFunction.XLookup("cd", Range("A2:A5"), Range("B2:B5")): P r
    r = Empty: r = WorksheetFunction.XLookup("zz", Range("A2:A5"), Range("B2:B5"), "none"): P r
    r = Empty: r = WorksheetFunction.XMatch("ef", Range("A2:A5")): P r
    r = Empty: r = Application.VLookup("cd", Range("A2:C5"), 2, False): P r
    r = Empty: r = Application.VLookup("zz", Range("A2:C5"), 2, False): P r
    r = Empty: r = IsError(Application.VLookup("zz", Range("A2:C5"), 2, False)): P r
    r = Empty: r = CStr(Application.Match("zz", Range("A2:A5"), 0)): P r
    r = Empty: r = TypeName(Application.Index(Range("A2:C5"), 2, 3)): P r
    r = Empty: r = Application.Index(Range("A2:C5"), 2, 3).Address: P r
    r = Empty: r = Application.Index(Range("A2:C5"), 0, 1).Address: P r
    r = Empty: r = Application.HLookup("Day", Range("A1:C5"), 2, 0): P r
    Lookups = Done()
End Function

Public Function Arrays() As String
    Dim r As Variant
    On Error Resume Next
    Dim v As Variant
    Begin
    v = WorksheetFunction.Transpose(Range("A1:A3").Value)
    P TypeName(v) & LBound(v) & UBound(v) & v(2)
    v = WorksheetFunction.Transpose(Array(1, 2, 3))
    P TypeName(v) & UBound(v, 1) & UBound(v, 2) & v(3, 1)
    v = WorksheetFunction.Transpose(Range("A1:C2"))
    P TypeName(v) & UBound(v, 1) & UBound(v, 2) & v(3, 2)
    v = Application.Transpose(Application.Transpose(Range("A1:C1")))
    P TypeName(v) & LBound(v) & UBound(v)
    v = WorksheetFunction.MMult(Range("B2:B3"), Range("B2:C2"))
    P UBound(v, 1) & UBound(v, 2) & v(2, 1)
    v = WorksheetFunction.MInverse(Evaluate("{1,2;3,4}"))
    P v(1, 1)
    r = Empty: r = WorksheetFunction.MDeterm(Evaluate("{1,2;3,4}")): P r
    v = WorksheetFunction.Frequency(Range("B2:B4"), Array(6, 10))
    P UBound(v, 1) & UBound(v, 2) & v(1, 1) & v(2, 1) & v(3, 1)
    v = WorksheetFunction.LinEst(Array(1, 2, 4), Array(1, 2, 3))
    P TypeName(v) & UBound(v) & Show(v(1))
    v = WorksheetFunction.Unique(Range("A2:A5"))
    P TypeName(v) & UBound(v, 1) & v(3, 1)
    v = WorksheetFunction.Sort(Range("B2:B4"), 1, -1)
    P UBound(v, 1) & v(1, 1)
    v = WorksheetFunction.Filter(Range("A2:B5"), Evaluate("A2:A5=""ab"""))
    P UBound(v, 1) & UBound(v, 2) & v(2, 2)
    v = WorksheetFunction.Sequence(2, 3)
    P UBound(v, 1) & UBound(v, 2) & v(2, 3)
    v = WorksheetFunction.Sequence(3)
    P TypeName(v) & v(2, 1)
    r = Empty: r = WorksheetFunction.Sequence(1): P r
    v = WorksheetFunction.SortBy(Range("A2:A4"), Range("B2:B4"), -1)
    P v(1, 1)
    v = WorksheetFunction.Trend(Array(1, 2, 3), Array(1, 2, 3), Array(4, 5))
    P TypeName(v) & UBound(v) & v(2)
    r = Empty: r = WorksheetFunction.Sum(Range("A1:C5").Value): P r
    r = Empty: r = WorksheetFunction.Sum(Evaluate("{1,2;3,4}")): P r
    v = Array(Array(1, 2), Array(3, 4))
    r = Empty: r = WorksheetFunction.Sum(v): P r
    r = Empty: r = WorksheetFunction.Index(v, 2, 1): P r
    v = WorksheetFunction.Munit(2)
    P v(1, 1) & v(1, 2)
    Arrays = Done()
End Function

Public Function Texts() As String
    Dim r As Variant
    On Error Resume Next
    Begin
    r = Empty: r = WorksheetFunction.Text(0.5, "0%"): P r
    r = Empty: r = WorksheetFunction.Text(1234.5, "#,##0.00"): P r
    r = Empty: r = WorksheetFunction.Text(1234.5, "#.##0,00"): P r
    r = Empty: r = WorksheetFunction.Text(43831, "yyyy-mm-dd"): P r
    r = Empty: r = WorksheetFunction.Text(43831, "JJJJ-MM-TT"): P r
    r = Empty: r = WorksheetFunction.Text(43831, "dddd"): P r
    r = Empty: r = WorksheetFunction.Text("x", "@@"): P r
    r = Empty: r = WorksheetFunction.Proper("the big name"): P r
    r = Empty: r = WorksheetFunction.Trim("  a   b "): P r
    r = Empty: r = WorksheetFunction.Clean("a" & vbTab & "b"): P r
    r = Empty: r = WorksheetFunction.Substitute("abab", "a", "x"): P r
    r = Empty: r = WorksheetFunction.Substitute("abab", "a", "x", 2): P r
    r = Empty: r = WorksheetFunction.Replace("abcdef", 2, 3, "-"): P r
    r = Empty: r = WorksheetFunction.Rept("ab", 3): P r
    r = Empty: r = WorksheetFunction.Rept("ab", -1): P r
    r = Empty: r = WorksheetFunction.Find("c", "abc"): P r
    r = Empty: r = WorksheetFunction.Find("z", "abc"): P r
    r = Empty: r = WorksheetFunction.Search("B", "abc"): P r
    r = Empty: r = WorksheetFunction.Dollar(12.345, 2): P r
    r = Empty: r = WorksheetFunction.USDollar(12.345, 2): P r
    r = Empty: r = WorksheetFunction.Fixed(1234.567, 1): P r
    r = Empty: r = WorksheetFunction.Fixed(1234.567, 1, True): P r
    r = Empty: r = WorksheetFunction.Roman(14): P r
    r = Empty: r = WorksheetFunction.Arabic("XIV"): P r
    r = Empty: r = WorksheetFunction.TextJoin(",", True, "a", "b"): P r
    r = Empty: r = WorksheetFunction.TextJoin(",", True, Range("A2:A4")): P r
    r = Empty: r = WorksheetFunction.Concat("a", "b", 5): P r
    r = Empty: r = WorksheetFunction.NumberValue("1.234,5", ",", "."): P r
    r = Empty: r = WorksheetFunction.Unichar(65): P r
    r = Empty: r = WorksheetFunction.Unicode("A"): P r
    r = Empty: r = WorksheetFunction.EncodeURL("a b&c"): P r
    r = Empty: r = WorksheetFunction.Base(10, 2): P r
    r = Empty: r = WorksheetFunction.Decimal("FF", 16): P r
    r = Empty: r = WorksheetFunction.Dec2Bin(10): P r
    r = Empty: r = WorksheetFunction.Dec2Hex(255, 4): P r
    r = Empty: r = WorksheetFunction.Bin2Dec("1010"): P r
    r = Empty: r = WorksheetFunction.Hex2Dec("FF"): P r
    r = Empty: r = WorksheetFunction.Hex2Dec("XX"): P r
    r = Empty: r = WorksheetFunction.Complex(1, 2): P r
    r = Empty: r = WorksheetFunction.ImSum("1+2i", "3+4i"): P r
    r = Empty: r = WorksheetFunction.ImReal("1+2i"): P r
    r = Empty: r = WorksheetFunction.ImAbs("3+4i"): P r
    r = Empty: r = WorksheetFunction.BahtText(5): P r
    r = Empty: r = WorksheetFunction.Asc("ABC"): P r
    r = Empty: r = WorksheetFunction.ValueToText(5): P r
    r = Empty: r = WorksheetFunction.ArrayToText(Range("A2:A3")): P r
    r = Empty: r = WorksheetFunction.Phonetic(Range("A2")): P r
    Texts = Done()
End Function

Public Function Numbers() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = WorksheetFunction.Pi: P r
    r = Empty: r = WorksheetFunction.Pi(): P r
    r = Empty: r = WorksheetFunction.Round(2.5, 0): P r
    r = Empty: r = WorksheetFunction.Round(-2.5, 0): P r
    r = Empty: r = WorksheetFunction.Round(1234.5, -2): P r
    r = Empty: r = WorksheetFunction.RoundUp(2.1, 0): P r
    r = Empty: r = WorksheetFunction.RoundDown(2.9, 0): P r
    r = Empty: r = WorksheetFunction.Ceiling(2.1, 0.5): P r
    r = Empty: r = WorksheetFunction.Floor(2.9, 0.5): P r
    r = Empty: r = WorksheetFunction.Ceiling_Math(-2.1): P r
    r = Empty: r = WorksheetFunction.MRound(10, 3): P r
    r = Empty: r = WorksheetFunction.Fact(5): P r
    r = Empty: r = WorksheetFunction.Fact(-1): P r
    r = Empty: r = WorksheetFunction.Combin(5, 2): P r
    r = Empty: r = WorksheetFunction.Permut(5, 2): P r
    r = Empty: r = WorksheetFunction.Gcd(12, 18): P r
    r = Empty: r = WorksheetFunction.Lcm(4, 6): P r
    r = Empty: r = WorksheetFunction.Power(2, 10): P r
    r = Empty: r = WorksheetFunction.Power("2", 10): P r
    r = Empty: r = WorksheetFunction.Power("x", 10): P r
    r = Empty: r = WorksheetFunction.Ln(1): P r
    r = Empty: r = WorksheetFunction.Ln(0): P r
    r = Empty: r = WorksheetFunction.Log(8, 2): P r
    r = Empty: r = WorksheetFunction.Log(100): P r
    r = Empty: r = WorksheetFunction.Log10(1000): P r
    r = Empty: r = WorksheetFunction.Radians(180): P r
    r = Empty: r = WorksheetFunction.Degrees(1): P r
    r = Empty: r = WorksheetFunction.Atan2(1, 1): P r
    r = Empty: r = WorksheetFunction.Asin(2): P r
    r = Empty: r = WorksheetFunction.Sinh(1): P r
    r = Empty: r = WorksheetFunction.Product(2, 3, 4): P r
    r = Empty: r = WorksheetFunction.Quotient(7, 2): P r
    r = Empty: r = WorksheetFunction.SumSq(3, 4): P r
    r = Empty: r = WorksheetFunction.Even(3): P r
    r = Empty: r = WorksheetFunction.Odd(2): P r
    r = Empty: r = WorksheetFunction.Convert(1, "m", "cm"): P r
    r = Empty: r = WorksheetFunction.Convert(1, "m", "kg"): P r
    r = Empty: r = WorksheetFunction.Bitand(6, 3): P r
    r = Empty: r = WorksheetFunction.Erf(1): P r
    r = Empty: r = WorksheetFunction.Gamma(5): P r
    r = Empty: r = WorksheetFunction.Delta(1, 1): P r
    Numbers = Done()
End Function

Public Function Days() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = WorksheetFunction.EDate(DateSerial(2020, 1, 31), 1): P r
    r = Empty: r = WorksheetFunction.EoMonth(DateSerial(2020, 1, 15), 0): P r
    r = Empty: r = CDate(WorksheetFunction.EoMonth(DateSerial(2020, 1, 15), 0)): P r
    r = Empty: r = WorksheetFunction.NetworkDays(DateSerial(2020, 1, 1), DateSerial(2020, 1, 31)): P r
    r = Empty: r = WorksheetFunction.WorkDay(DateSerial(2020, 1, 1), 10): P r
    r = Empty: r = WorksheetFunction.NetworkDays_Intl(DateSerial(2020, 1, 1), DateSerial(2020, 1, 31), 11): P r
    r = Empty: r = WorksheetFunction.WeekNum(DateSerial(2020, 1, 31), 21): P r
    r = Empty: r = WorksheetFunction.IsoWeekNum(DateSerial(2020, 1, 31)): P r
    r = Empty: r = WorksheetFunction.Weekday(DateSerial(2020, 1, 31), 2): P r
    r = Empty: r = WorksheetFunction.YearFrac(DateSerial(2020, 1, 1), DateSerial(2020, 7, 1)): P r
    r = Empty: r = WorksheetFunction.Days360(DateSerial(2020, 1, 1), DateSerial(2020, 7, 1)): P r
    r = Empty: r = WorksheetFunction.Days(DateSerial(2020, 7, 1), DateSerial(2020, 1, 1)): P r
    r = Empty: r = WorksheetFunction.Weekday("1.1.2020"): P r
    Days = Done()
End Function

Public Function Money() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = WorksheetFunction.Pmt(0.05 / 12, 60, 10000): P r
    r = Empty: r = WorksheetFunction.Pv(0.05, 10, -100): P r
    r = Empty: r = WorksheetFunction.Fv(0.05, 10, -100): P r
    r = Empty: r = WorksheetFunction.NPer(0.05, -100, 500): P r
    r = Empty: r = WorksheetFunction.Rate(10, -100, 800): P r
    r = Empty: r = WorksheetFunction.Ipmt(0.01, 1, 12, 1000): P r
    r = Empty: r = WorksheetFunction.Ppmt(0.01, 1, 12, 1000): P r
    r = Empty: r = WorksheetFunction.Npv(0.1, 100, 200): P r
    r = Empty: r = WorksheetFunction.Irr(Array(-100, 60, 60)): P r
    r = Empty: r = WorksheetFunction.Irr(Array(100, 60)): P r
    r = Empty: r = WorksheetFunction.Sln(1000, 100, 5): P r
    r = Empty: r = WorksheetFunction.Ddb(1000, 100, 5, 1): P r
    r = Empty: r = WorksheetFunction.Effect(0.05, 12): P r
    r = Empty: r = WorksheetFunction.DollarDe(1.02, 16): P r
    Money = Done()
End Function

Public Function Otherwise() As String
    Dim r As Variant
    On Error Resume Next
    Dim f As WorksheetFunction, o As Object
    Set f = Application.WorksheetFunction
    r = Empty: r = f.Max(1, 2): P r
    Set o = Application.WorksheetFunction
    r = Empty: r = o.Max(1, 2): P r
    r = Empty: r = o.NoSuch(1): P r
    r = Empty: r = o.Fact(-1): P r
    r = Empty: r = Application.Fact(-1): P r
    r = Empty: r = Application.Fact("x"): P r
    r = Empty: r = WorksheetFunction.Fact("x"): P r
    r = Empty: r = Application.Norm_S_Dist(0, True): P r
    r = Empty: r = Application.IsError(CVErr(xlErrNA)): P r
    r = Empty: r = Application.Sum(CVErr(xlErrNA), 1): P r
    r = Empty: r = Application.Sum(): P r
    r = Empty: r = Application.Pi(): P r
    r = Empty: r = Application.Pi: P r
    r = Empty: r = Application.And(True, False): P r
    r = Empty: r = Application.If(True, 1, 2): P r
    r = Empty: r = Application.Today(): P r
    r = Empty: r = Application.Offset(Range("A1"), 1, 1): P r
    r = Empty: r = Application.Average(Range("Z1:Z5")): P r
    r = Empty: r = Application.Exp(1): P r
    r = Empty: r = Application.Abs(-1): P r
    r = Empty: r = Application.Average("a"): P r
    r = Empty: r = Application.CountA(): P r
    r = Empty: r = Err.Number: P r
    r = Empty: r = WorksheetFunction.Sum(1, , 3): P r
    r = Empty: r = WorksheetFunction.CountIf(Array(1, 2), 1): P r
    Otherwise = Done()
End Function
