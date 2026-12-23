' Objects that stand for their default member, calls found when the program runs that do not fit, and the order of arguments.
' Not asked: what an operator or a function makes of an object of a class that is in a Variant (v + 1, InStr(v, "2")). Excel gives the default member's value itself for it, a
' mistake it does not make with objects of its own (a cell that holds 12: 13).
'== Questions
Option Explicit
Public Function Default_Ops() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant
    On Error Resume Next
    d = 12: Set v = d: Set o = d
    x = Empty: x = -v: P x
    x = Empty: x = Not v: P x
    x = Empty: x = v < 13: P x
    x = Empty: x = v > 13: P x
    x = Empty: x = v = d: P x
    x = Empty: x = v = "12": P x
    x = Empty: x = v = 12: P x
    x = Empty: x = +v: P x
    x = Empty: x = v Is d: P x
    x = Empty: x = o + 1: P x
    x = Empty: x = 1 + o: P x
    x = Empty: x = o & "x": P x
    x = Empty: x = d + 1: P x
    x = Empty: x = o * o: P x
    x = Empty: x = d ^ 2: P x
    x = Empty: x = o Mod 5: P x
    x = Empty: x = o Like "1*": P x
    x = Empty: x = o < d: P x
    Default_Ops = Done()
End Function
Public Function Default_OpsTyped() As String
    Dim v As Variant, d As New DeftL, o As Object, x As Variant
    On Error Resume Next
    d.Value = 12: Set v = d: Set o = d
    x = Empty: x = -v: P x
    x = Empty: x = Not v: P x
    x = Empty: x = v < 13: P x
    x = Empty: x = v > 13: P x
    x = Empty: x = v = d: P x
    x = Empty: x = v = "12": P x
    x = Empty: x = v = 12: P x
    x = Empty: x = +v: P x
    x = Empty: x = v Is d: P x
    x = Empty: x = o + 1: P x
    x = Empty: x = 1 + o: P x
    x = Empty: x = o & "x": P x
    x = Empty: x = d + 1: P x
    x = Empty: x = o * o: P x
    x = Empty: x = d ^ 2: P x
    x = Empty: x = o Mod 5: P x
    x = Empty: x = o Like "1*": P x
    x = Empty: x = o < d: P x
    Default_OpsTyped = Done()
End Function
Public Function Function_1() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = Len(o): P x
    Function_1 = Done()
End Function
Public Function Function_2() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = Hex(v): P x
    Function_2 = Done()
End Function
Public Function Function_3() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = Abs(v): P x
    Function_3 = Done()
End Function
Public Function Function_4() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = Left(v, 1): P x
    Function_4 = Done()
End Function
Public Function Function_5() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = Mid(v, 2): P x
    Function_5 = Done()
End Function
Public Function Function_6() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = Round(v, 1): P x
    Function_6 = Done()
End Function
Public Function Function_7() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = Int(v): P x
    Function_7 = Done()
End Function
Public Function Function_8() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = Sgn(v): P x
    Function_8 = Done()
End Function
Public Function Function_9() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = CStr(v): P x
    Function_9 = Done()
End Function
Public Function Function_10() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = CLng(v): P x
    Function_10 = Done()
End Function
Public Function Function_11() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = CBool(v): P x
    Function_11 = Done()
End Function
Public Function Function_12() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = CVar(v): P x
    Function_12 = Done()
End Function
Public Function Function_13() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = TypeName(v): P x
    Function_13 = Done()
End Function
Public Function Function_14() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = VarType(v): P x
    Function_14 = Done()
End Function
Public Function Function_15() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = IsNumeric(v): P x
    Function_15 = Done()
End Function
Public Function Function_16() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = IsNumeric(t): P x
    Function_16 = Done()
End Function
Public Function Function_17() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = VarType(t): P x
    Function_17 = Done()
End Function
Public Function Function_18() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = IsDate(v): P x
    Function_18 = Done()
End Function
Public Function Function_19() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = IsEmpty(v): P x
    Function_19 = Done()
End Function
Public Function Function_20() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = IsNull(v): P x
    Function_20 = Done()
End Function
Public Function Function_21() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = IsArray(v): P x
    Function_21 = Done()
End Function
Public Function Function_22() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = IsError(v): P x
    Function_22 = Done()
End Function
Public Function Function_23() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = IsObject(v): P x
    Function_23 = Done()
End Function
Public Function Function_24() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = IsMissing(v): P x
    Function_24 = Done()
End Function
Public Function Function_25() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = Val(v): P x
    Function_25 = Done()
End Function
Public Function Function_26() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = Str(v): P x
    Function_26 = Done()
End Function
Public Function Function_27() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = Asc(v): P x
    Function_27 = Done()
End Function
Public Function Function_28() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = UCase(v): P x
    Function_28 = Done()
End Function
Public Function Function_29() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = Format(v, "0.0"): P x
    Function_29 = Done()
End Function
Public Function Function_30() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = Array(v)(0): P x
    Function_30 = Done()
End Function
Public Function Function_31() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = Join(Array(v, 1), "-"): P x
    Function_31 = Done()
End Function
Public Function Function_32() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = Choose(1, v): P x
    Function_32 = Done()
End Function
Public Function Function_33() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = IIf(True, v, 1): P x
    Function_33 = Done()
End Function
Public Function Function_34() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = Switch(True, v): P x
    Function_34 = Done()
End Function
Public Function Function_35() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = String(2, v): P x
    Function_35 = Done()
End Function
Public Function Function_36() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = Space(v) & "|": P x
    Function_36 = Done()
End Function
Public Function Function_37() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = CDate(v): P x
    Function_37 = Done()
End Function
Public Function Function_38() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = CVErr(v): P x
    Function_38 = Done()
End Function
Public Function Function_39() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = CVar(t): P x
    Function_39 = Done()
End Function
Public Function Function_40() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = IsDate(t): P x
    Function_40 = Done()
End Function
Public Function Function_41() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = IsEmpty(t): P x
    Function_41 = Done()
End Function
Public Function Function_42() As String
    Dim v As Variant, d As New Deft, o As Object, x As Variant, t As New Thing
    On Error Resume Next
    d = 12: Set v = d: Set o = d: x = TypeName(t): P x
    Function_42 = Done()
End Function
Public Function Default_Kinds() As String
    Dim d As New Deft, x As Variant
    On Error Resume Next
    d = "1.1.2000": x = IsDate(d): P x: x = IsNumeric(d): P x
    d = Empty: x = IsEmpty(d): P x: x = VarType(d): P x: d = Null: x = IsNull(d): P x: x = VarType(d): P x: d = Array(1): x = IsArray(d): P x: x = VarType(d): P x: x = TypeName(d): P x
    d = CVErr(5): x = IsError(d): P x: x = VarType(d): P x
    Default_Kinds = Done()
End Function
Public Function Default_Loops() As String
    Dim v As Variant, d As New Deft, x As Variant, c As New Collection, i As Long, s As String, l As Long
    On Error Resume Next
    d = 12: c.Add d: c.Add d: x = 0
    For i = 1 To 2: x = x + c(i): P x: Next
    x = 1 + c(1): P x: s = c(1): P s: l = c(1): P l: x = "a" & c(1): P x
    If c(1) = 12 Then P "same" Else P "other"
    Select Case c(1): Case 12: P "same": Case Else: P "other": End Select
    For i = c(1) To 13: P i: Next
    Default_Loops = Done()
End Function
Public Function Default_Let() As String
    Dim b As New Box, d As New Deft, o As Object, v As Variant, bo As Object, t As New Thing, dl As New DeftL, k As New Several2
    On Error Resume Next
    d = 12: Set o = d: Set v = d: Set bo = b: dl.Value = 3
    b.Either = d: P Went(): b.Either = o: P Went(): b.Either = v: P Went(): b.Either = t: P Went(): b.Either = 5: P Went(): Set b.Either = d: P Went()
    bo.Either = d: P Went(): bo.Either = o: P Went(): bo.Either = v: P Went(): bo.Either = t: P Went(): bo.Either = 5: P Went(): Set bo.Either = d: P Went()
    b.Typed = d: P Went(): b.Typed = o: P Went(): b.Typed = v: P Went(): b.Typed = t: P Went(): bo.Typed = d: P Went(): bo.Typed = v: P Went(): bo.Typed = t: P Went()
    b.Any1 = d: P b.Any1: b.Any1 = v: P b.Any1: b.Any1 = t: P b.Any1: Set b.Any1 = d: P b.Any1: b.Any1 = 7: P b.Any1: P d.Value
    Set b.Any1 = Nothing: b.Any1 = 5: bo.Any1 = d: P b.Any1: bo.Any1 = t: P b.Any1: Set bo.Any1 = d: P b.Any1: bo.Any1 = 8: P b.Any1: P d.Value
    d = 12: b.OnlyLet = d: P Went(): bo.OnlyLet = d: P Went(): Set bo.OnlyLet = d: P Went(): bo.OnlySet = d: P Went(): bo.OnlySet = 5: P Went()
    bo.Deft1 = 6: P b.Deft1.Value: bo.Thing1 = 5: P 0: bo.Deft1 = t: P 0
    k(1) = d: P Went(): k(1) = t: P Went(): k(1) = 5: P Went(): Set k(1) = d: P Went(): Set o = k: o(1) = d: P Went(): o(1) = t: P Went(): Set o(1) = d: P Went()
    v = Array(1, 2): v(0) = d: P v(0): v(1) = t: P v(1): Set v(1) = t: P v(1)
    Default_Let = Done()
End Function
Public Function Default_SetLet() As String
    Dim b As New Box, d As New Deft
    On Error Resume Next
    Set b.OnlyLet = d: P Went()
    Default_SetLet = Done()
End Function
Public Function Default_LetRead1() As String
    Dim b As New Box, t As New Thing
    On Error Resume Next
    b.Thing1 = t: P 0
    Default_LetRead1 = Done()
End Function
Public Function Default_LetRead2() As String
    Dim b As New Box, t As New Thing
    On Error Resume Next
    b.Deft1 = 5: P b.Deft1.Value
    Default_LetRead2 = Done()
End Function
Public Function Default_LetRead3() As String
    Dim b As New Box, dl As New DeftL
    On Error Resume Next
    dl.Value = 3: b.Deft1 = dl: P b.Deft1.Value
    Default_LetRead3 = Done()
End Function
Public Function Default_LenOf() As String
    Dim d As New Deft, x As Variant
    On Error Resume Next
    d = 12: x = Len(d): P x
    Default_LenOf = Done()
End Function
Public Function ByRef_1() As String
    Dim d As Deft, v As Variant, o As Object, t As New Thing, l As New DeftL
    On Error Resume Next
    Set d = New Deft: d = 1: ChangeV d: P d.Value: P TypeName(d)
    ByRef_1 = Done()
End Function
Public Function ByRef_2() As String
    Dim d As Deft, v As Variant, o As Object, t As New Thing, l As New DeftL
    On Error Resume Next
    Set d = New Deft: d = 1: ChangeN d: P d.Value: P TypeName(d)
    ByRef_2 = Done()
End Function
Public Function ByRef_3() As String
    Dim d As Deft, v As Variant, o As Object, t As New Thing, l As New DeftL
    On Error Resume Next
    Set o = New Deft: ChangeV o: P TypeName(o): P o.Value
    ByRef_3 = Done()
End Function
Public Function ByRef_4() As String
    Dim d As Deft, v As Variant, o As Object, t As New Thing, l As New DeftL
    On Error Resume Next
    Set v = New Deft: ChangeV v: P TypeName(v)
    ByRef_4 = Done()
End Function
Public Function ByRef_5() As String
    Dim d As Deft, v As Variant, o As Object, t As New Thing, l As New DeftL
    On Error Resume Next
    ChangeV t: P TypeName(t)
    ByRef_5 = Done()
End Function
Public Function ByRef_6() As String
    Dim d As Deft, v As Variant, o As Object, t As New Thing, l As New DeftL
    On Error Resume Next
    ChangeN l: P l.Value: P TypeName(l)
    ByRef_6 = Done()
End Function
Public Function ByRef_7() As String
    Dim d As Deft, v As Variant, o As Object, t As New Thing, l As New DeftL
    On Error Resume Next
    ChangeV l: P l.Value: P TypeName(l)
    ByRef_7 = Done()
End Function
Public Function ByRef_8() As String
    Dim d As Deft, v As Variant, o As Object, t As New Thing, l As New DeftL
    On Error Resume Next
    Set o = Nothing: ChangeV o: P TypeName(o)
    ByRef_8 = Done()
End Function
Public Function ByRef_9() As String
    Dim d As Deft, v As Variant, o As Object, t As New Thing, l As New DeftL
    On Error Resume Next
    ChangeS o: P TypeName(o)
    ByRef_9 = Done()
End Function
Public Function ByRef_10() As String
    Dim d As Deft, v As Variant, o As Object, t As New Thing, l As New DeftL
    On Error Resume Next
    ChangeS v: P TypeName(v)
    ByRef_10 = Done()
End Function
Public Function ByRef_11() As String
    Dim d As Deft, v As Variant, o As Object, t As New Thing, l As New DeftL
    On Error Resume Next
    Set o = New Deft: ChangeA o: P TypeName(o): P TypeName(o.Value)
    ByRef_11 = Done()
End Function
Public Function ByRef_12() As String
    Dim d As Deft, v As Variant, o As Object, t As New Thing, l As New DeftL
    On Error Resume Next
    Set o = New Deft: ChangeAll o: P TypeName(o): P o.Value
    ByRef_12 = Done()
End Function
Public Function ByRef_13() As String
    Dim d As Deft, v As Variant, o As Object, t As New Thing, l As New DeftL
    On Error Resume Next
    ChangeAll v: P TypeName(v)
    ByRef_13 = Done()
End Function
Public Function ByRef_14() As String
    Dim d As Deft, v As Variant, o As Object, t As New Thing, l As New DeftL
    On Error Resume Next
    ChangeAll l: P l.Value
    ByRef_14 = Done()
End Function
Public Function Text_Same() As String
    Dim x As Variant
    On Error Resume Next
    x = StrComp(ChrW(185), "1", vbTextCompare): P x
    x = StrComp(ChrW(178), "2", vbTextCompare): P x
    x = StrComp(ChrW(179), "3", vbTextCompare): P x
    x = StrComp(ChrW(8304), "0", vbTextCompare): P x
    x = StrComp(ChrW(8309), "5", vbTextCompare): P x
    x = StrComp(ChrW(8320), "0", vbTextCompare): P x
    x = StrComp(ChrW(8322), "2", vbTextCompare): P x
    x = StrComp(ChrW(170), "a", vbTextCompare): P x
    x = StrComp(ChrW(186), "o", vbTextCompare): P x
    x = StrComp(ChrW(8482), "T" & "M", vbTextCompare): P x
    x = StrComp(ChrW(9312), "1", vbTextCompare): P x
    x = StrComp(ChrW(9313), "2", vbTextCompare): P x
    x = StrComp(ChrW(64257), "f" & "i", vbTextCompare): P x
    x = StrComp(ChrW(64256), "f" & "f", vbTextCompare): P x
    x = StrComp(ChrW(189), "1" & "/" & "2", vbTextCompare): P x
    x = StrComp(ChrW(8230), "." & "." & ".", vbTextCompare): P x
    x = StrComp(ChrW(8217), "'", vbTextCompare): P x
    x = StrComp(ChrW(8211), "-", vbTextCompare): P x
    x = StrComp(ChrW(8722), "-", vbTextCompare): P x
    x = StrComp(ChrW(173), "", vbTextCompare): P x
    x = StrComp(ChrW(160), " ", vbTextCompare): P x
    x = StrComp(ChrW(8203), "", vbTextCompare): P x
    x = StrComp(ChrW(8491), ChrW(197), vbTextCompare): P x
    x = StrComp(ChrW(937), ChrW(8486), vbTextCompare): P x
    x = StrComp(ChrW(956), ChrW(181), vbTextCompare): P x
    x = StrComp(ChrW(319), "L", vbTextCompare): P x
    x = StrComp(ChrW(329), "'" & "n", vbTextCompare): P x
    x = StrComp(ChrW(452), "D", vbTextCompare): P x
    x = StrComp(ChrW(383), "s", vbTextCompare): P x
    x = StrComp(ChrW(305), "i", vbTextCompare): P x
    x = StrComp(ChrW(304), "i", vbTextCompare): P x
    x = StrComp(ChrW(962), ChrW(963), vbTextCompare): P x
    x = StrComp(ChrW(913), "A", vbTextCompare): P x
    x = StrComp(ChrW(1040), "A", vbTextCompare): P x
    Text_Same = Done()
End Function
Private Sub ChangeV(v As Variant)
    v = "changed"
End Sub
Private Sub ChangeV2(v As Variant)
    v = v & "2"
End Sub
Private Sub ChangeV3(v As Variant)
    v = Empty
End Sub
Private Sub ChangeN(v As Variant)
    v = 77
End Sub
Private Sub ChangeS(v As Variant)
    Set v = New Thing
End Sub
Private Sub ChangeA(v As Variant)
    v = Array(1)
End Sub
Private Sub ChangeAll(ParamArray p() As Variant)
    p(0) = 1
End Sub
Public Function Late_Kinds() As String
    Dim o As Object, r As Variant, t As New Thing, d As New Deft, v As Variant
    On Error Resume Next
    Set o = t: d = 12: v = Array(1, 2)
    r = Empty: o.ReadOnly = 5: P 0
    r = Empty: Set o.ReadOnly = t: P 0
    r = Empty: r = o.WriteOnly: P r
    r = Empty: o.WriteOnly 5: P 0
    r = Empty: Set o.WriteOnly = t: P 0
    r = Empty: o.WriteOnly = 5: P 0
    r = Empty: o.WriteOnly(1) = 5: P 0
    r = Empty: r = o.Items()(1): P r
    r = Empty: r = o.Items(1): P r
    r = Empty: r = o.Items: P r
    r = Empty: r = o.DoIt(): P r
    r = Empty: r = o.DoIt(1): P r
    r = Empty: o.DoIt 1: P 0
    r = Empty: o.DoIt = 5: P 0
    r = Empty: r = o.Me1(1): P r
    r = Empty: r = o.Me1.Number: P r
    r = Empty: r = o.Me1().Number: P r
    r = Empty: o.Me1 = 5: P 0
    r = Empty: Set o.Me1 = t: P 0
    r = Empty: r = o.Me1: P r
    r = Empty: Set r = o.Me1: P r
    r = Empty: r = o.Deft1(1): P r
    r = Empty: r = o.Deft1: P r
    r = Empty: o.Deft1 = 7: P 0
    r = Empty: r = o.Deft1: P r
    r = Empty: r = o.Box1(5): P r
    r = Empty: o.Box1(5) = 6: P 0
    r = Empty: r = o.Box1(5): P r
    r = Empty: r = o.Box1()(5): P r
    r = Empty: r = o.Any2(1): P r
    r = Empty: r = o.Any2(1, 2): P r
    r = Empty: r = o.Any2(): P r
    r = Empty: r = o.Any2(b:=1): P r
    r = Empty: r = o.Nope(1): P r
    r = Empty: r = o.Nope: P r
    r = Empty: o.Nope: P 0
    r = Empty: r = o.Add2(c:=2): P r
    r = Empty: r = o.Add2(1, 2, c:=2): P r
    r = Empty: r = o.Add2(1, a:=2): P r
    r = Empty: r = o.Add2(1, b:=2): P r
    r = Empty: r = o.Add2(1, B:="x"): P r
    r = Empty: r = o.Add2(1): P r
    r = Empty: r = o.Add2: P r
    r = Empty: r = o.Add2(1, 2, 3): P r
    r = Empty: r = o.Add2(, 2): P r
    r = Empty: r = o.Add2(1, Nothing): P r
    r = Empty: r = o.Add2(1, t): P r
    r = Empty: r = o.Add2(1, d): P r
    r = Empty: o.Number = 5: P 0
    r = Empty: r = o.Number(1): P r
    r = Empty: o.Number(1) = 5: P 0
    r = Empty: Set o.Number = t: P 0
    r = Empty: r = o.Number.x: P r
    r = Empty: r = o.Number!x: P r
    r = Empty: r = o.Array1(1): P r
    r = Empty: o.Array1(1) = 9: P 0
    r = Empty: r = o.Array1(1): P r
    r = Empty: r = o.Array1: P TypeName(r)
    r = Empty: o.Array1 = 5: P 0
    r = Empty: r = o.Array1: P r
    r = Empty: o.Array1(1) = 5: P 0
    r = Empty: Set o.Array1 = d: r = o.Array1: P r
    r = Empty: o.Array1 = 8: r = o.Array1: P r
    r = Empty: r = o.Array1(1): P r
    r = Empty: r = o(1): P r
    r = Empty: o(1) = 5: P 0
    r = Empty: r = o: P r
    r = Empty: o = 5: P 0
    r = Empty: r = o!x: P r
    Late_Kinds = Done()
End Function
Public Function Late_Variant() As String
    Dim v As Variant, r As Variant, t As New Thing, d As New Deft, n As Variant
    On Error Resume Next
    r = Empty: r = v.Number: P r: v.Number = 5: P 0: Set v = Nothing: r = v.Number: P r: v = 5: r = v.Number: P r: v = "x": r = v.Number: P r: v = Null: r = v.Number: P r
    r = Empty: v = 5: r = v(1): P r: v = Empty: r = v(1): P r: v = Null: r = v(1): P r: v = "abc": r = v(1): P r: Set v = Nothing: r = v(1): P r: v = Array(1, 2): r = v(1): P r: r = v(1, 1): P r: r = v(5): P r: r = v(): P r: v(5) = 1: P 0: v(1) = 7: P v(1): v("0") = 3: P v(0): v(d) = 1: P 0
    Set v = t: r = Empty: r = v.Number: P r: v.Number = 7: P t.Number: r = v(1): P r: Set v = d: r = v(1): P r: v = 5: P v
    Late_Variant = Done()
End Function
Public Function Set_From() As String
    Dim v As Variant, x As Variant, c As New Collection, a As Variant, d As Object, f(2) As Variant, t As New Thing, o As Object, l As Variant
    On Error Resume Next
    x = 5: c.Add 5: c.Add "a": c.Add Empty: c.Add Null: c.Add CVErr(3): c.Add Array(1): a = Array(1, 2): Set d = c: Set o = t: Set l = c
    Set v = x: P 0
    Set v = c(1): P 0
    Set v = c(2): P 0
    Set v = c(3): P 0
    Set v = c(4): P 0
    Set v = c(5): P 0
    Set v = c(6): P 0
    Set v = c.Item(1): P 0
    Set v = d(1): P 0
    Set v = d.Item(1): P 0
    Set v = d(3): P 0
    Set v = a(0): P 0
    Set v = f(0): P 0
    Set v = t.Any2(1): P 0
    Set v = t.Any2(): P 0
    Set v = t.Items(): P 0
    Set v = t.Items: P 0
    Set v = o.Any2(1): P 0
    Set v = o.Number: P 0
    Set v = o.Items: P 0
    Set v = l(1): P 0
    Set_From = Done()
End Function
Public Function Set_Odd1() As String
    Dim v As Variant, x As Variant, c As New Collection, t As New Thing
    On Error Resume Next
    x = 5: c.Add 5
    Set v = (x): P 0
    Set_Odd1 = Done()
End Function
Public Function Set_Odd2() As String
    Dim v As Variant, x As Variant, c As New Collection, t As New Thing
    On Error Resume Next
    x = 5: c.Add 5
    Set v = IIf(True, 5, 6): P 0
    Set_Odd2 = Done()
End Function
Public Function Set_Odd3() As String
    Dim v As Variant, x As Variant, c As New Collection, t As New Thing
    On Error Resume Next
    x = 5: c.Add 5
    Set v = Array(1): P 0
    Set_Odd3 = Done()
End Function
Public Function Set_Odd4() As String
    Dim v As Variant, x As Variant, c As New Collection, t As New Thing
    On Error Resume Next
    x = 5: c.Add 5
    Set v = CVar(5): P 0
    Set_Odd4 = Done()
End Function
Public Function Set_Odd5() As String
    Dim v As Variant, x As Variant, c As New Collection, t As New Thing
    On Error Resume Next
    x = 5: c.Add 5
    Set v = t.Items()(1): P 0
    Set_Odd5 = Done()
End Function
Public Function Set_Odd6() As String
    Dim v As Variant, x As Variant, c As New Collection, t As New Thing
    On Error Resume Next
    x = 5: c.Add 5
    Set v = x + 1: P 0
    Set_Odd6 = Done()
End Function
Public Function Set_Odd7() As String
    Dim v As Variant, x As Variant, c As New Collection, t As New Thing
    On Error Resume Next
    x = 5: c.Add 5
    Set v = (c(1)): P 0
    Set_Odd7 = Done()
End Function
Public Function Set_Odd8() As String
    Dim v As Variant, x As Variant, c As New Collection, t As New Thing
    On Error Resume Next
    x = 5: c.Add 5
    Set v = Null: P 0
    Set_Odd8 = Done()
End Function
Public Function Set_Odd9() As String
    Dim v As Variant, x As Variant, c As New Collection, t As New Thing
    On Error Resume Next
    x = 5: c.Add 5
    Set v = Empty: P 0
    Set_Odd9 = Done()
End Function
Public Function Set_Typed() As String
    Dim v As Object, x As Variant, c As New Collection, a As Variant, d As Object, f(2) As Variant, t As New Thing, o As Object, l As Variant, w As Thing
    On Error Resume Next
    x = 5: c.Add 5: c.Add "a": c.Add Empty: c.Add Null: c.Add CVErr(3): c.Add Array(1): c.Add New Collection: a = Array(1, 2): Set d = c: Set o = t: Set l = c
    Set v = x: P 0
    Set v = c(1): P 0
    Set v = c(2): P 0
    Set v = c(3): P 0
    Set v = c(4): P 0
    Set v = c(5): P 0
    Set v = c(6): P 0
    Set v = c.Item(1): P 0
    Set v = d(1): P 0
    Set v = d.Item(1): P 0
    Set v = d(3): P 0
    Set v = a(0): P 0
    Set v = f(0): P 0
    Set v = t.Any2(1): P 0
    Set v = t.Any2(): P 0
    Set v = t.Items(): P 0
    Set v = t.Items: P 0
    Set v = o.Any2(1): P 0
    Set v = o.Number: P 0
    Set v = o.Items: P 0
    Set v = l(1): P 0
    Set w = x: P 0
    Set w = c(1): P 0
    Set w = c(2): P 0
    Set w = c(3): P 0
    Set w = c(4): P 0
    Set w = c(5): P 0
    Set w = c(6): P 0
    Set w = c.Item(1): P 0
    Set w = d(1): P 0
    Set w = d.Item(1): P 0
    Set w = d(3): P 0
    Set w = a(0): P 0
    Set w = f(0): P 0
    Set w = t.Any2(1): P 0
    Set w = t.Any2(): P 0
    Set w = t.Items(): P 0
    Set w = t.Items: P 0
    Set w = o.Any2(1): P 0
    Set w = o.Number: P 0
    Set w = o.Items: P 0
    Set w = l(1): P 0
    Set w = c(7): P 0
    Set_Typed = Done()
End Function
Public Function Order_Library() As String
    Dim i As Long, s As String, r As Variant, c As New Collection, v As Variant, a(5) As Long, t As New Thing, o As Object, n As Variant
    On Error Resume Next
    s = "abcdefgh": Set o = t
    r = Empty: i = 1: n = 1: r = Mid(s, i, Bump(i)): P r
    r = Empty: i = 1: n = 1: r = Mid(s, Bump(i), i): P r
    r = Empty: i = 1: n = 1: r = Mid(s, i + 0, Bump(i)): P r
    r = Empty: i = 1: n = 1: r = DateSerial(2000 + i, Bump(i), i): P r
    r = Empty: i = 1: n = 1: r = i & Bump(i): P r
    r = Empty: i = 1: n = 1: r = Array(i, Bump(i), i)(0): P r
    r = Empty: i = 1: n = 1: r = Array(i, Bump(i), i)(2): P r
    r = Empty: i = 1: n = 1: r = InStr(i, s, Chr$(96 + Bump(i))): P r
    r = Empty: i = 1: n = 1: r = InStr(i, s, Chr$(96 + Bump(i)), vbTextCompare): P r
    r = Empty: i = 1: n = 1: r = Left$(s, i) & Left$(s, Bump(i)) & Left$(s, i): P r
    r = Empty: i = 1: n = 1: r = RGB(i, Bump(i), i): P r
    r = Empty: i = 1: n = 1: r = Hex(i) & Hex(Bump(i)): P r
    r = Empty: i = 1: n = 1: r = IIf(i = 1, Bump(i), i): P r
    r = Empty: i = 1: n = 1: r = Choose(i, Bump(i), i): P r
    r = Empty: i = 1: n = 1: r = Format(i, String(Bump(i), "0")): P r
    r = Empty: i = 1: n = 1: r = Replace(s, Chr$(96 + i), Bump(i)): P r
    r = Empty: i = 1: n = 1: r = Join(Array(i, Bump(i)), "-"): P r
    r = Empty: i = 1: n = 1: r = Three(i, Bump(i), i): P r
    r = Empty: i = 1: n = 1: r = Three(i + 0, Bump(i), i + 0): P r
    r = Empty: i = 1: n = 1: r = t.Three(i, Bump(i), i): P r
    r = Empty: i = 1: n = 1: r = o.Three(i, Bump(i), i): P r
    r = Empty: i = 1: n = 1: r = t.Three(i + 0, Bump(i), i + 0): P r
    r = Empty: i = 1: n = 1: r = o.Three(i + 0, Bump(i), i + 0): P r
    r = Empty: i = 1: n = 1: c.Add i, "k" & Bump(i): r = c(c.Count): P r
    r = Empty: i = 1: n = 1: c.Add Bump(i), "q" & i: r = c("q2"): P r
    r = Empty: i = 1: n = 1: Set v = c: v.Add i, "r" & Bump(i): r = c(c.Count): P r
    r = Empty: i = 1: n = 1: a(i) = Bump(i): r = a(1) & a(2): P r
    r = Empty: i = 1: n = 1: a(Bump(i)) = i: r = a(1) & a(2): P r
    r = Empty: i = 1: n = 1: r = Three(b:=Bump(i), a:=i, c:=i): P r
    r = Empty: i = 1: n = 1: r = Round(i / 3, Bump(i)): P r
    r = Empty: i = 1: n = 1: r = Three((i), Bump(i), (i)): P r
    r = Empty: i = 1: n = 1: r = Three(n, Bump2(n), n): P r
    r = Empty: i = 1: n = 1: r = Three(n + 0, Bump2(n), n): P r
    r = Empty: i = 1: n = 1: r = Mid$(s, n, Bump2(n)): P r
    r = Empty: i = 1: n = 1: r = StrComp(Chr$(95 + i), Chr$(94 + Bump(i))): P r
    Order_Library = Done()
End Function
Public Function Order_Errors() As String
    Dim z As Long, x As String, r As Variant, c As New Collection, v As Variant, t As New Thing, o As Object
    On Error Resume Next
    x = "x": Set o = t
    z = 0: r = Three(1 / z, CLng(x), 1): P 0
    z = 0: r = Three(CLng(x), 1 / z, 1): P 0
    z = 0: r = Three(1 / z, Bump(z) & CLng(x), 1): P 0
    z = 0: r = Mid(x, 1 / z, CLng(x)): P 0
    z = 0: r = Mid(x, CLng(x), 1 / z): P 0
    z = 0: r = Mid$(1 / z, CLng(x)): P 0
    z = 0: r = t.Three(1 / z, CLng(x), 1): P 0
    z = 0: r = o.Three(1 / z, CLng(x), 1): P 0
    z = 0: r = o.Three(CLng(x), 1 / z, 1): P 0
    z = 0: c.Add 1 / z, CLng(x): P 0
    z = 0: r = Array(1 / z, CLng(x)): P 0
    z = 0: r = CLng(x) + 1 / z: P 0
    z = 0: r = Three(1 / z, Abs(x), 1): P 0
    z = 0: r = Three(1 / z, Len(x) + x, 1): P 0
    z = 0: r = Three(1 / z, Left(x, -1), 1): P 0
    z = 0: r = Three(Left(x, -1), 1 / z, 1): P 0
    z = 0: r = Three(Fix(x), 1 / z, 1): P 0
    z = 0: r = Three(1 / z, Sgn(x), 1): P 0
    z = 0: r = Three(Hex(x), 1 / z, 1): P 0
    z = 0: r = Three(CStr(CVErr(5)), 1 / z, 1): P 0
    z = 0: r = Three(UBound(v), 1 / z, 1): P 0
    z = 0: r = Three(CDate(x), 1 / z, 1): P 0
    z = 0: r = Three(CVar(1 / z), CDbl(x), 1): P 0
    z = 0: r = Three(CBool(x), 1 / z, 1): P 0
    z = 0: r = Three(Int(x), 1 / z, 1): P 0
    z = 0: r = Three(CDec(x), 1 / z, 1): P 0
    z = 0: r = Three(CVErr(x), 1 / z, 1): P 0
    z = 0: r = Three(IIf(x, 1, 1), 1 / z, 1): P 0
    z = 0: r = Three(StrComp(x, Null) + x, 1 / z, 1): P 0
    z = 0: r = Three(Sqr(-1), 1 / z, 1): P 0
    z = 0: r = Three(Val(x) \ 0, 1 / z, 1): P 0
    Order_Errors = Done()
End Function
Private Function Bump(n As Long) As Long
    n = n + 1
    Bump = n
End Function
Private Function Bump2(n As Variant) As Long
    n = n + 1
    Bump2 = n
End Function
Private Function Three(ByVal a As Variant, ByVal b As Variant, ByVal c As Variant) As String
    Three = a & "," & b & "," & c
End Function
Private Function Went() As String
    Went = "$" & trail & "/" & Err.Number
    trail = ""
    Err.Clear
End Function
'== Common
Option Explicit
Public trail As String
'== Deft class
Option Explicit
Private v As Variant
Public Property Get Value() As Variant
Attribute Value.VB_UserMemId = 0
    Value = v
End Property
Public Property Let Value(ByVal x As Variant)
Attribute Value.VB_UserMemId = 0
    v = x
End Property
'== DeftL class
Option Explicit
Private v As Long
Public Property Get Value() As Long
Attribute Value.VB_UserMemId = 0
    Value = v
End Property
Public Property Let Value(ByVal x As Long)
Attribute Value.VB_UserMemId = 0
    v = x
End Property
'== Several2 class
Option Explicit
Private kept As Variant
Public Property Get Item(ByVal i As Long) As Variant
Attribute Item.VB_UserMemId = 0
    Item = TypeName(kept)
End Property
Public Property Let Item(ByVal i As Long, ByVal x As Variant)
Attribute Item.VB_UserMemId = 0
    trail = trail & "let" & TypeName(x)
End Property
Public Property Set Item(ByVal i As Long, ByVal x As Variant)
Attribute Item.VB_UserMemId = 0
    trail = trail & "set" & TypeName(x)
End Property
'== Box class
Option Explicit
Public Any1 As Variant
Private one As New Deft
Private two As Thing
Public Property Let Either(ByVal v As Variant)
    trail = trail & "let" & TypeName(v)
End Property
Public Property Set Either(ByVal v As Variant)
    trail = trail & "set" & TypeName(v)
End Property
Public Property Let Typed(ByVal v As Long)
    trail = trail & "let" & v
End Property
Public Property Let OnlyLet(ByVal v As Variant)
    trail = trail & "let" & TypeName(v)
End Property
Public Property Set OnlySet(ByVal v As Variant)
    trail = trail & "set" & TypeName(v)
End Property
Public Property Get Deft1() As Deft
    Set Deft1 = one
End Property
Public Property Get Thing1() As Thing
    Set Thing1 = two
End Property
'== Thing class
Option Explicit
Public Array1 As Variant
Private d As New Deft
Private n As Long
Private s As New Several3
Private Sub Class_Initialize()
    Array1 = Array(4, 5, 6)
    n = 5
End Sub
Public Property Get Number() As Long
    Number = n
End Property
Public Property Let Number(ByVal x As Long)
    n = x
End Property
Public Property Get ReadOnly() As Long
    ReadOnly = 1
End Property
Public Property Let WriteOnly(ByVal n As Long)
End Property
Public Function Add2(ByVal a As Long, ByVal b As Long) As Long
    Add2 = a * 10 + b
End Function
Public Function Three(ByVal a As Variant, ByVal b As Variant, ByVal c As Variant) As String
    Three = a & "," & b & "," & c
End Function
Public Sub DoIt()
End Sub
Public Property Get Me1() As Thing
    Set Me1 = Me
End Property
Public Property Get Deft1() As Deft
    Set Deft1 = d
End Property
Public Property Get Box1() As Several3
    Set Box1 = s
End Property
Public Function Any2(Optional ByVal a As Variant) As Variant
    Any2 = TypeName(a)
End Function
Public Function Items() As Variant
    Items = Array(5, 6, 7)
End Function
'== Several3 class
Option Explicit
Private kept As Variant
Public Property Get Item(ByVal i As Long) As Variant
Attribute Item.VB_UserMemId = 0
    Item = kept
End Property
Public Property Let Item(ByVal i As Long, ByVal x As Variant)
Attribute Item.VB_UserMemId = 0
    kept = i & "=" & x
End Property
