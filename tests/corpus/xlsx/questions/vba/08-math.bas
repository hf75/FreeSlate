' Mathematics, chance, finance and the functions that tell what a value is.
'== Questions
Option Explicit
Private Function Numbers(ByVal how As Long) As String
    Dim i As Long, s As String
    Select Case how
        Case 1: Rnd -1: Randomize 1
        Case 2: Rnd -1: Randomize 12345.678
        Case 3: Rnd -5
        Case 4: Rnd -0.5
        Case 5: Rnd -1: Randomize -7
        Case 6: Rnd -1: Randomize 0
        Case 7: Rnd -1: Randomize 1E+20
        Case 8: Rnd -1: Randomize "3"
        Case 9: Rnd -123456789
        Case 10: Rnd -1: Randomize 1: Randomize 1
        Case 11: Rnd -1: Randomize 1: Randomize 2
        Case 12: Rnd -1: Randomize #1/2/2003 4:05:06 AM#
        Case 13: Rnd -1: Randomize 16777216
        Case 14: Rnd -1: Randomize 0.1
        Case 15: Rnd -1E+30
        Case 16: Rnd -1E-30
    End Select
    For i = 1 To 5
        s = s & Bits(Rnd) & " "
    Next
    s = s & Bits(Rnd(0)) & " " & Bits(Rnd(1)) & " " & Bits(Rnd(-1)) & " " & Bits(Rnd)
    Numbers = s
End Function

Public Function Math_Chance() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Numbers(1): P r
    r = Empty: r = Numbers(2): P r
    r = Empty: r = Numbers(3): P r
    r = Empty: r = Numbers(4): P r
    r = Empty: r = Numbers(5): P r
    r = Empty: r = Numbers(6): P r
    r = Empty: r = Numbers(7): P r
    r = Empty: r = Numbers(8): P r
    r = Empty: r = Numbers(9): P r
    r = Empty: r = Numbers(10): P r
    r = Empty: r = Numbers(11): P r
    r = Empty: r = Numbers(12): P r
    r = Empty: r = Numbers(13): P r
    r = Empty: r = Numbers(14): P r
    r = Empty: r = Numbers(15): P r
    r = Empty: r = Numbers(16): P r
    Math_Chance = Done()
End Function

Public Function Math_Functions() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Exp(1): P r
    r = Empty: r = Exp(0): P r
    r = Empty: r = Exp(709): P r
    r = Empty: r = Exp(710): P r
    r = Empty: r = Exp(-800): P r
    r = Empty: r = Log(10): P r
    r = Empty: r = Log(0): P r
    r = Empty: r = Log(-1): P r
    r = Empty: r = Log(1): P r
    r = Empty: r = Log(2.718281828459045): P r
    r = Empty: r = Sin(1): P r
    r = Empty: r = Sin(1E+10): P r
    r = Empty: r = Sin(1E+300): P r
    r = Empty: r = Cos(1): P r
    r = Empty: r = Tan(1): P r
    r = Empty: r = Tan(1.5707963267948966): P r
    r = Empty: r = Atn(1): P r
    r = Empty: r = Atn(1E+300): P r
    r = Empty: r = Sqr(2): P r
    r = Empty: r = Sqr(-1): P r
    r = Empty: r = Sqr(0): P r
    r = Empty: r = Exp("1"): P r
    r = Empty: r = Sqr(Null): P r
    r = Empty: r = Sin(Empty): P r
    r = Empty: r = Sqr("abc"): P r
    r = Empty: r = Sgn("-5"): P r
    r = Empty: r = Sgn(Null): P r
    r = Empty: r = Sgn(-0.1): P r
    r = Empty: r = Abs("-5"): P r
    r = Empty: r = Abs(True): P r
    r = Empty: r = Abs(-32768): P r
    r = Empty: r = Abs(-32767 - 1): P r
    r = Empty: r = Abs(CByte(5)): P r
    r = Empty: r = Abs(-1.5@): P r
    r = Empty: r = Abs(#1/2/2000#): P r
    r = Empty: r = Int("1,5"): P r
    r = Empty: r = Int(-1.5@): P r
    r = Empty: r = Fix("-1,5"): P r
    r = Empty: r = Int(True): P r
    r = Empty: r = Int(#1/2/2000 12:00:00 PM#): P r
    r = Empty: r = Int(1E+300): P r
    r = Empty: r = Int(-0.1): P r
    r = Empty: r = Fix(-0.1): P r
    r = Empty: r = TypeName(Abs("-5")): P r
    r = Empty: r = TypeName(Int("5")): P r
    r = Empty: r = TypeName(Sgn(5.5)): P r
    r = Empty: r = TypeName(Sqr(4)): P r
    r = Empty: r = Int(2.9999999999999999): P r
    r = Empty: r = Exp(Log(5)): P r
    r = Empty: r = Sin(3.141592653589793): P r
    r = Empty: r = Cos(3.141592653589793 / 2): P r
    r = Empty: r = Log(8) / Log(2): P r
    r = Empty: r = Exp(0.5): P r
    r = Empty: r = Tan(0.5): P r
    r = Empty: r = Atn(0.5): P r
    r = Empty: r = Cos(100): P r
    r = Empty: r = Sin(100): P r
    r = Empty: r = Log(0.5): P r
    r = Empty: r = Exp(-1): P r
    r = Empty: r = Exp(10): P r
    Math_Functions = Done()
End Function

Public Function Math_Finance() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Pmt(0.01, 12, 1000): P r
    r = Empty: r = Pmt(0, 12, 1000): P r
    r = Empty: r = Pmt(0.01, 12, 1000, 500): P r
    r = Empty: r = Pmt(0.01, 12, 1000, 500, 1): P r
    r = Empty: r = Pmt(0.01, 0, 1000): P r
    r = Empty: r = PV(0.01, 12, 100): P r
    r = Empty: r = PV(0, 12, 100): P r
    r = Empty: r = PV(0.01, 12, 100, 50, 1): P r
    r = Empty: r = FV(0.01, 12, 100): P r
    r = Empty: r = FV(0, 12, 100): P r
    r = Empty: r = FV(0.01, 12, 100, 1000, 1): P r
    r = Empty: r = NPer(0.01, -100, 1000): P r
    r = Empty: r = NPer(0, -100, 1000): P r
    r = Empty: r = NPer(0.01, -100, 1000, 0, 1): P r
    r = Empty: r = NPer(0.01, 100, 1000): P r
    r = Empty: r = NPer(0.01, -5, 1000): P r
    r = Empty: r = Rate(12, -100, 1000): P r
    r = Empty: r = Rate(12, -100, 1000, 0, 1): P r
    r = Empty: r = Rate(12, -100, 1000, 0, 0, 0.5): P r
    r = Empty: r = Rate(12, 100, 1000): P r
    r = Empty: r = Rate(0, -100, 1000): P r
    r = Empty: r = IPmt(0.01, 1, 12, 1000): P r
    r = Empty: r = IPmt(0.01, 5, 12, 1000): P r
    r = Empty: r = IPmt(0.01, 1, 12, 1000, 0, 1): P r
    r = Empty: r = IPmt(0.01, 13, 12, 1000): P r
    r = Empty: r = IPmt(0.01, 0, 12, 1000): P r
    r = Empty: r = PPmt(0.01, 1, 12, 1000): P r
    r = Empty: r = PPmt(0.01, 12, 12, 1000): P r
    r = Empty: r = PPmt(0.01, 13, 12, 1000): P r
    r = Empty: r = SLN(1000, 100, 5): P r
    r = Empty: r = SLN(1000, 100, 0): P r
    r = Empty: r = SYD(1000, 100, 5, 1): P r
    r = Empty: r = SYD(1000, 100, 5, 5): P r
    r = Empty: r = SYD(1000, 100, 5, 6): P r
    r = Empty: r = SYD(1000, 100, 5, 0): P r
    r = Empty: r = DDB(1000, 100, 5, 1): P r
    r = Empty: r = DDB(1000, 100, 5, 5): P r
    r = Empty: r = DDB(1000, 100, 5, 1, 1.5): P r
    r = Empty: r = DDB(1000, 100, 5, 6): P r
    r = Empty: r = DDB(1000, 100, 5, 0): P r
    r = Empty: r = DDB(1000, 0, 5, 5): P r
    r = Empty: r = DDB(1000, 100, 2, 1, 5): P r
    r = Empty: r = DDB(1000, 100, 5, 2.5): P r
    r = Empty: r = Finance_(1): P r
    r = Empty: r = Finance_(2): P r
    r = Empty: r = Finance_(3): P r
    r = Empty: r = Finance_(4): P r
    r = Empty: r = Finance_(5): P r
    r = Empty: r = Finance_(6): P r
    r = Empty: r = Finance_(7): P r
    r = Empty: r = Finance_(8): P r
    r = Empty: r = Finance_(9): P r
    r = Empty: r = Finance_(10): P r
    Math_Finance = Done()
End Function
Private Function Finance_(ByVal which As Long) As Variant
    Dim v(4) As Double, w(1) As Double
    v(0) = -70000: v(1) = 22000: v(2) = 25000: v(3) = 28000: v(4) = 31000
    w(0) = 5: w(1) = 6
    Select Case which
        Case 1: Finance_ = IRR(v)
        Case 2: Finance_ = IRR(v, 0.5)
        Case 3: Finance_ = MIRR(v, 0.1, 0.12)
        Case 4: Finance_ = NPV(0.1, v)
        Case 5: Finance_ = NPV(0, v)
        Case 6: Finance_ = IRR(w)
        Case 7: Finance_ = NPV(-1, v)
        Case 8: Finance_ = MIRR(w, 0.1, 0.12)
        Case 9: Finance_ = NPV(-0.5, v)
        Case 10: Finance_ = IRR(v, -0.9)
    End Select
End Function

Private Function Obj_() As Object
    Set Obj_ = New Collection
End Function

Public Function Math_Kinds1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = VarType(Empty): P r
    r = Empty: r = TypeName(Empty): P r
    r = Empty: r = IsArray(Empty): P r
    r = Empty: r = IsDate(Empty): P r
    r = Empty: r = IsEmpty(Empty): P r
    r = Empty: r = IsError(Empty): P r
    r = Empty: r = IsNull(Empty): P r
    r = Empty: r = IsNumeric(Empty): P r
    r = Empty: r = IsObject(Empty): P r
    r = Empty: r = VarType(Null): P r
    r = Empty: r = TypeName(Null): P r
    r = Empty: r = IsArray(Null): P r
    r = Empty: r = IsDate(Null): P r
    r = Empty: r = IsEmpty(Null): P r
    r = Empty: r = IsError(Null): P r
    r = Empty: r = IsNull(Null): P r
    r = Empty: r = IsNumeric(Null): P r
    r = Empty: r = IsObject(Null): P r
    r = Empty: r = VarType(True): P r
    r = Empty: r = TypeName(True): P r
    r = Empty: r = IsArray(True): P r
    r = Empty: r = IsDate(True): P r
    r = Empty: r = IsEmpty(True): P r
    r = Empty: r = IsError(True): P r
    r = Empty: r = IsNull(True): P r
    r = Empty: r = IsNumeric(True): P r
    r = Empty: r = IsObject(True): P r
    r = Empty: r = VarType(CByte(1)): P r
    r = Empty: r = TypeName(CByte(1)): P r
    r = Empty: r = IsArray(CByte(1)): P r
    r = Empty: r = IsDate(CByte(1)): P r
    r = Empty: r = IsEmpty(CByte(1)): P r
    r = Empty: r = IsError(CByte(1)): P r
    r = Empty: r = IsNull(CByte(1)): P r
    r = Empty: r = IsNumeric(CByte(1)): P r
    r = Empty: r = IsObject(CByte(1)): P r
    r = Empty: r = VarType(1): P r
    r = Empty: r = TypeName(1): P r
    r = Empty: r = IsArray(1): P r
    r = Empty: r = IsDate(1): P r
    r = Empty: r = IsEmpty(1): P r
    r = Empty: r = IsError(1): P r
    r = Empty: r = IsNull(1): P r
    r = Empty: r = IsNumeric(1): P r
    r = Empty: r = IsObject(1): P r
    r = Empty: r = VarType(1&): P r
    r = Empty: r = TypeName(1&): P r
    r = Empty: r = IsArray(1&): P r
    r = Empty: r = IsDate(1&): P r
    r = Empty: r = IsEmpty(1&): P r
    r = Empty: r = IsError(1&): P r
    r = Empty: r = IsNull(1&): P r
    r = Empty: r = IsNumeric(1&): P r
    r = Empty: r = IsObject(1&): P r
    r = Empty: r = VarType(1^): P r
    r = Empty: r = TypeName(1^): P r
    r = Empty: r = IsArray(1^): P r
    r = Empty: r = IsDate(1^): P r
    r = Empty: r = IsEmpty(1^): P r
    r = Empty: r = IsError(1^): P r
    r = Empty: r = IsNull(1^): P r
    r = Empty: r = IsNumeric(1^): P r
    r = Empty: r = IsObject(1^): P r
    r = Empty: r = VarType(1!): P r
    r = Empty: r = TypeName(1!): P r
    r = Empty: r = IsArray(1!): P r
    r = Empty: r = IsDate(1!): P r
    r = Empty: r = IsEmpty(1!): P r
    r = Empty: r = IsError(1!): P r
    r = Empty: r = IsNull(1!): P r
    r = Empty: r = IsNumeric(1!): P r
    r = Empty: r = IsObject(1!): P r
    r = Empty: r = VarType(1#): P r
    r = Empty: r = TypeName(1#): P r
    r = Empty: r = IsArray(1#): P r
    r = Empty: r = IsDate(1#): P r
    r = Empty: r = IsEmpty(1#): P r
    r = Empty: r = IsError(1#): P r
    r = Empty: r = IsNull(1#): P r
    r = Empty: r = IsNumeric(1#): P r
    r = Empty: r = IsObject(1#): P r
    r = Empty: r = VarType(1@): P r
    r = Empty: r = TypeName(1@): P r
    r = Empty: r = IsArray(1@): P r
    r = Empty: r = IsDate(1@): P r
    r = Empty: r = IsEmpty(1@): P r
    r = Empty: r = IsError(1@): P r
    r = Empty: r = IsNull(1@): P r
    r = Empty: r = IsNumeric(1@): P r
    r = Empty: r = IsObject(1@): P r
    r = Empty: r = VarType(CDec(1)): P r
    r = Empty: r = TypeName(CDec(1)): P r
    r = Empty: r = IsArray(CDec(1)): P r
    r = Empty: r = IsDate(CDec(1)): P r
    r = Empty: r = IsEmpty(CDec(1)): P r
    r = Empty: r = IsError(CDec(1)): P r
    r = Empty: r = IsNull(CDec(1)): P r
    r = Empty: r = IsNumeric(CDec(1)): P r
    r = Empty: r = IsObject(CDec(1)): P r
    r = Empty: r = VarType(#1/2/2000#): P r
    Math_Kinds1 = Done()
End Function

Public Function Math_Kinds2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = TypeName(#1/2/2000#): P r
    r = Empty: r = IsArray(#1/2/2000#): P r
    r = Empty: r = IsDate(#1/2/2000#): P r
    r = Empty: r = IsEmpty(#1/2/2000#): P r
    r = Empty: r = IsError(#1/2/2000#): P r
    r = Empty: r = IsNull(#1/2/2000#): P r
    r = Empty: r = IsNumeric(#1/2/2000#): P r
    r = Empty: r = IsObject(#1/2/2000#): P r
    r = Empty: r = VarType("a"): P r
    r = Empty: r = TypeName("a"): P r
    r = Empty: r = IsArray("a"): P r
    r = Empty: r = IsDate("a"): P r
    r = Empty: r = IsEmpty("a"): P r
    r = Empty: r = IsError("a"): P r
    r = Empty: r = IsNull("a"): P r
    r = Empty: r = IsNumeric("a"): P r
    r = Empty: r = IsObject("a"): P r
    r = Empty: r = VarType("12"): P r
    r = Empty: r = TypeName("12"): P r
    r = Empty: r = IsArray("12"): P r
    r = Empty: r = IsDate("12"): P r
    r = Empty: r = IsEmpty("12"): P r
    r = Empty: r = IsError("12"): P r
    r = Empty: r = IsNull("12"): P r
    r = Empty: r = IsNumeric("12"): P r
    r = Empty: r = IsObject("12"): P r
    r = Empty: r = VarType(CVErr(5)): P r
    r = Empty: r = TypeName(CVErr(5)): P r
    r = Empty: r = IsArray(CVErr(5)): P r
    r = Empty: r = IsDate(CVErr(5)): P r
    r = Empty: r = IsEmpty(CVErr(5)): P r
    r = Empty: r = IsError(CVErr(5)): P r
    r = Empty: r = IsNull(CVErr(5)): P r
    r = Empty: r = IsNumeric(CVErr(5)): P r
    r = Empty: r = IsObject(CVErr(5)): P r
    r = Empty: r = VarType(Nothing): P r
    r = Empty: r = TypeName(Nothing): P r
    r = Empty: r = IsArray(Nothing): P r
    r = Empty: r = IsDate(Nothing): P r
    r = Empty: r = IsEmpty(Nothing): P r
    r = Empty: r = IsError(Nothing): P r
    r = Empty: r = IsNull(Nothing): P r
    r = Empty: r = IsNumeric(Nothing): P r
    r = Empty: r = IsObject(Nothing): P r
    r = Empty: r = VarType(Array(1)): P r
    r = Empty: r = TypeName(Array(1)): P r
    r = Empty: r = IsArray(Array(1)): P r
    r = Empty: r = IsDate(Array(1)): P r
    r = Empty: r = IsEmpty(Array(1)): P r
    r = Empty: r = IsError(Array(1)): P r
    r = Empty: r = IsNull(Array(1)): P r
    r = Empty: r = IsNumeric(Array(1)): P r
    r = Empty: r = IsObject(Array(1)): P r
    r = Empty: r = VarType(Obj_()): P r
    r = Empty: r = TypeName(Obj_()): P r
    r = Empty: r = IsArray(Obj_()): P r
    r = Empty: r = IsDate(Obj_()): P r
    r = Empty: r = IsEmpty(Obj_()): P r
    r = Empty: r = IsError(Obj_()): P r
    r = Empty: r = IsNull(Obj_()): P r
    r = Empty: r = IsNumeric(Obj_()): P r
    r = Empty: r = IsObject(Obj_()): P r
    r = Empty: r = VarType(Split("a b")): P r
    r = Empty: r = TypeName(Split("a b")): P r
    r = Empty: r = IsArray(Split("a b")): P r
    r = Empty: r = IsDate(Split("a b")): P r
    r = Empty: r = IsEmpty(Split("a b")): P r
    r = Empty: r = IsError(Split("a b")): P r
    r = Empty: r = IsNull(Split("a b")): P r
    r = Empty: r = IsNumeric(Split("a b")): P r
    r = Empty: r = IsObject(Split("a b")): P r
    r = Empty: r = VarType(""): P r
    r = Empty: r = TypeName(""): P r
    r = Empty: r = IsArray(""): P r
    r = Empty: r = IsDate(""): P r
    r = Empty: r = IsEmpty(""): P r
    r = Empty: r = IsError(""): P r
    r = Empty: r = IsNull(""): P r
    r = Empty: r = IsNumeric(""): P r
    r = Empty: r = IsObject(""): P r
    r = Empty: r = VarType("1.2.2003"): P r
    r = Empty: r = TypeName("1.2.2003"): P r
    r = Empty: r = IsArray("1.2.2003"): P r
    r = Empty: r = IsDate("1.2.2003"): P r
    r = Empty: r = IsEmpty("1.2.2003"): P r
    r = Empty: r = IsError("1.2.2003"): P r
    r = Empty: r = IsNull("1.2.2003"): P r
    r = Empty: r = IsNumeric("1.2.2003"): P r
    r = Empty: r = IsObject("1.2.2003"): P r
    Math_Kinds2 = Done()
End Function

Public Function Math_Others1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = IIf(True, 1, 2): P r
    r = Empty: r = IIf(Null, 1, 2): P r
    r = Empty: r = IIf("True", 1, 2): P r
    r = Empty: r = IIf(0.1, 1, 2): P r
    r = Empty: r = IIf("abc", 1, 2): P r
    r = Empty: r = Choose(1, "a", "b"): P r
    r = Empty: r = Choose(2.9, "a", "b"): P r
    r = Empty: r = Choose(0, "a", "b"): P r
    r = Empty: r = Choose(3, "a", "b"): P r
    r = Empty: r = Choose(Null, "a"): P r
    r = Empty: r = Choose("2", "a", "b"): P r
    r = Empty: r = Switch(False, 1, True, 2): P r
    r = Empty: r = Switch(False, 1): P r
    r = Empty: r = Switch(True, 1, True, 2): P r
    r = Empty: r = Switch(True): P r
    r = Empty: r = Switch(Null, 1, True, 2): P r
    r = Empty: r = Partition(5, 0, 100, 10): P r
    r = Empty: r = Partition(-5, 0, 100, 10): P r
    r = Empty: r = Partition(105, 0, 100, 10): P r
    r = Empty: r = Partition(100, 0, 100, 10): P r
    r = Empty: r = Partition(5, 0, 100, 1): P r
    r = Empty: r = Partition(5, 5, 5, 1): P r
    r = Empty: r = Partition(5, -1, 100, 10): P r
    r = Empty: r = Partition(5, 0, 100, 0): P r
    r = Empty: r = Partition(Null, 0, 100, 10): P r
    r = Empty: r = Partition(1000, 0, 100, 7): P r
    r = Empty: r = Partition(99, 0, 100, 7): P r
    r = Empty: r = Partition(7, 1, 1000, 100): P r
    r = Empty: r = RGB(1, 2, 3): P r
    r = Empty: r = RGB(255, 255, 255): P r
    r = Empty: r = RGB(256, 0, 300): P r
    r = Empty: r = RGB(-1, 0, 0): P r
    r = Empty: r = QBColor(0): P r
    r = Empty: r = QBColor(1): P r
    r = Empty: r = QBColor(2): P r
    r = Empty: r = QBColor(3): P r
    r = Empty: r = QBColor(4): P r
    r = Empty: r = QBColor(5): P r
    r = Empty: r = QBColor(6): P r
    r = Empty: r = QBColor(7): P r
    r = Empty: r = QBColor(8): P r
    r = Empty: r = QBColor(9): P r
    r = Empty: r = QBColor(10): P r
    r = Empty: r = QBColor(11): P r
    r = Empty: r = QBColor(12): P r
    r = Empty: r = QBColor(13): P r
    r = Empty: r = QBColor(14): P r
    r = Empty: r = QBColor(15): P r
    r = Empty: r = QBColor(16): P r
    r = Empty: r = QBColor(-1): P r
    r = Empty: r = TypeName(Array()): P r
    r = Empty: r = UBound(Array()): P r
    r = Empty: r = LBound(Array()): P r
    r = Empty: r = UBound(Array(1, 2)): P r
    r = Empty: r = TypeName(Array(1)(0)): P r
    r = Empty: r = CVErr(2042): P r
    r = Empty: r = CVErr(-1): P r
    r = Empty: r = CVErr(70000): P r
    r = Empty: r = CStr(CVErr(2042)): P r
    r = Empty: r = CVErr(2042) = CVErr(2042): P r
    r = Empty: r = IsError(CVErr(1)): P r
    r = Empty: r = Error(5) = Error(1000): P r
    r = Empty: r = Error(13) = Error(1000): P r
    r = Empty: r = Error$(9) = Error$(1): P r
    r = Empty: r = Error(1000) = Error(1): P r
    r = Empty: r = Error(0): P r
    r = Empty: r = Error(-1) = Error(1): P r
    r = Empty: r = Error(65536): P r
    r = Empty: r = IsMissing(1): P r
    r = Empty: r = IsMissing(Empty): P r
    r = Empty: r = TypeName(IIf(True, 1, 2.5)): P r
    r = Empty: r = CBool("Falsch"): P r
    r = Empty: r = CBool(""): P r
    r = Empty: r = CBool("0,0"): P r
    r = Empty: r = CDate(True): P r
    r = Empty: r = CVDate(5): P r
    r = Empty: r = CLngPtr(5): P r
    r = Empty: r = TypeName(CLngPtr(5)): P r
    r = Empty: r = CVar(5): P r
    Math_Others1 = Done()
End Function

Public Function Math_Others2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = TypeName(CVar(5@)): P r
    r = Empty: r = TypeName(1 + 1.5!): P r
    r = Empty: r = TypeName(1& * 1!): P r
    r = Empty: r = TypeName(7 \ 2.5): P r
    r = Empty: r = TypeName(2 ^ 2): P r
    r = Empty: r = TypeName(-CByte(1)): P r
    r = Empty: r = TypeName(Not 1.5): P r
    r = Empty: r = TypeName(5 / 2): P r
    r = Empty: r = TypeName(#1/2/2000# - #1/1/2000#): P r
    r = Empty: r = TypeName(True + True): P r
    r = Empty: r = TypeName(1 = 1): P r
    r = Empty: r = TypeName(1 & 1): P r
    r = Empty: r = TypeName(Empty + Empty): P r
    Math_Others2 = Done()
End Function
Public Function Math_ErrorTexts() As String
    Dim i As Long, s As String
    For i = 1 To 1100
        If Error$(i) <> Error$(1) Then s = s & i & vbLf
    Next
    Math_ErrorTexts = s
End Function
