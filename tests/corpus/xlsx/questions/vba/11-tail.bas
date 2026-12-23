' Compiled one by one: every module is a program of its own, with those whose names begin with its name and "_".
' What does not compile answers with the words of Excel's message; what does, with "ok".
'== TItem1
Option Explicit
Public Function Item1() As String
    Item1 = "ok"
    Dim v: v = Array("x", 5): Input #1, v(0)
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TItem2
Option Explicit
Public Function Item2() As String
    Item2 = "ok"
    Dim v: v = Array("x", 5): Line Input #1, v(0)
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TItem3
Option Explicit
Public Function Item3() As String
    Item3 = "ok"
    Dim v: v = Array("x", 5): Get #1, , v(0)
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TItem4
Option Explicit
Public Function Item4() As String
    Item4 = "ok"
    Dim v: v = Array("x", 5): Put #1, , v(0)
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TItem5
Option Explicit
Public Function Item5() As String
    Item5 = "ok"
    Dim v: v = Array("x", 5): For Each v(0) In Array(1): Next
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TItem6
Option Explicit
Public Function Item6() As String
    Item6 = "ok"
    Dim v: v = Array("x", 5): RSet v(0) = "a"
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TItem7
Option Explicit
Public Function Item7() As String
    Item7 = "ok"
    Dim v: v = Array("x", 5): MidB(v(0), 1) = "a"
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TItem8
Option Explicit
Public Function Item8() As String
    Item8 = "ok"
    Dim v: v = Array("x", 5): Mid(v(1), 1) = "a": If v(1) <> "a" Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TItem9
Option Explicit
Public Function Item9() As String
    Item9 = "ok"
    Dim o As Object: Set o = New Collection: o.Add "x": Mid(o(1), 1) = "a"
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TItem10
Option Explicit
Public Function Item10() As String
    Item10 = "ok"
    Dim o As Object: Set o = New Collection: o.Add "x": LSet o(1) = "a"
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TItem11
Option Explicit
Public Function Item11() As String
    Item11 = "ok"
    Dim o: Set o = New Collection: o.Add "x": Mid(o(1), 1) = "a"
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TItem12
Option Explicit
Public Function Item12() As String
    Item12 = "ok"
    Dim o: Set o = New Collection: o.Add "x": LSet o(1) = "a"
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TItem13
Option Explicit
Public Function Item13() As String
    Item13 = "ok"
    Dim o: Set o = New Collection: o.Add 5: Input #1, o(1)
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TItem14
Option Explicit
Public Function Item14() As String
    Item14 = "ok"
    Dim v: v = Array("x", 5): ReDim v(0)(5)
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TItem15
Option Explicit
Public Function Item15() As String
    Item15 = "ok"
    Dim v: v = Array("x", 5): Erase v(0)
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TItem16
Option Explicit
Public Function Item16() As String
    Item16 = "ok"
    Dim v: v = Array(Array(1, 2)): Erase v(0): If UBound(v(0)) <> 0 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TItem17
Option Explicit
Public Function Item17() As String
    Item17 = "ok"
    Dim v: v = Array("x", 5): P v(1): If v(1) <> 6 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TItem18
Option Explicit
Public Function Item18() As String
    Item18 = "ok"
    Dim v: v = Array("x", 5): R v(1): If v(1) <> 6 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TItem19
Option Explicit
Public Function Item19() As String
    Item19 = "ok"
    Dim v: v = Array(5): v(0) = v(0) + 1: If v(0) <> 6 Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TItem20
Option Explicit
Public Function Item20() As String
    Item20 = "ok"
    Dim v: v = Array("x"): Mid(v(0), 1, 1) = "abc": If v(0) <> "a" Then Error 1000
End Function
Sub P(x As Variant): x = x + 1: End Sub
Sub R(x): x = x + 1: End Sub
'== TBehind1
Option Explicit
Public Function Behind1() As String
    Behind1 = "ok"
    Dim c As New TBehind1_C: c.F(1)(2)
End Function
'== TBehind1_C class
Property Get I(x) As Variant
I = Array(1, 2)
End Property
Function F(x) As Object
Set F = Me
End Function
Property Get A() As Variant
A = Array(1, 2)
End Property
'== TBehind2
Option Explicit
Public Function Behind2() As String
    Behind2 = "ok"
    Dim c As New TBehind2_C: c.F(1) (2)
End Function
'== TBehind2_C class
Property Get I(x) As Variant
I = Array(1, 2)
End Property
Function F(x) As Object
Set F = Me
End Function
Property Get A() As Variant
A = Array(1, 2)
End Property
'== TBehind3
Option Explicit
Public Function Behind3() As String
    Behind3 = "ok"
    Dim c As New TBehind3_C: c.F (1)(2)
End Function
'== TBehind3_C class
Property Get I(x) As Variant
I = Array(1, 2)
End Property
Function F(x) As Object
Set F = Me
End Function
Property Get A() As Variant
A = Array(1, 2)
End Property
'== TBehind4
Option Explicit
Public Function Behind4() As String
    Behind4 = "ok"
    Dim c As New TBehind4_C: c.F (1) (2)
End Function
'== TBehind4_C class
Property Get I(x) As Variant
I = Array(1, 2)
End Property
Function F(x) As Object
Set F = Me
End Function
Property Get A() As Variant
A = Array(1, 2)
End Property
'== TBehind5
Option Explicit
Public Function Behind5() As String
    Behind5 = "ok"
    Dim c As New TBehind5_C: c.I(1)(2)
End Function
'== TBehind5_C class
Property Get I(x) As Variant
I = Array(1, 2)
End Property
Function F(x) As Object
Set F = Me
End Function
Property Get A() As Variant
A = Array(1, 2)
End Property
'== TBehind6
Option Explicit
Public Function Behind6() As String
    Behind6 = "ok"
    Dim c As New TBehind6_C: c.I(1) (2)
End Function
'== TBehind6_C class
Property Get I(x) As Variant
I = Array(1, 2)
End Property
Function F(x) As Object
Set F = Me
End Function
Property Get A() As Variant
A = Array(1, 2)
End Property
'== TBehind7
Option Explicit
Public Function Behind7() As String
    Behind7 = "ok"
    Dim c As New TBehind7_C: c.F(1).F(2)
End Function
'== TBehind7_C class
Property Get I(x) As Variant
I = Array(1, 2)
End Property
Function F(x) As Object
Set F = Me
End Function
Property Get A() As Variant
A = Array(1, 2)
End Property
'== TBehind8
Option Explicit
Public Function Behind8() As String
    Behind8 = "ok"
    Dim c As New TBehind8_C: c.F(1).F (2)
End Function
'== TBehind8_C class
Property Get I(x) As Variant
I = Array(1, 2)
End Property
Function F(x) As Object
Set F = Me
End Function
Property Get A() As Variant
A = Array(1, 2)
End Property
'== TBehind9
Option Explicit
Public Function Behind9() As String
    Behind9 = "ok"
    Dim c As New TBehind9_C: c.F (1).F
End Function
'== TBehind9_C class
Property Get I(x) As Variant
I = Array(1, 2)
End Property
Function F(x) As Object
Set F = Me
End Function
Property Get A() As Variant
A = Array(1, 2)
End Property
'== TBehind10
Option Explicit
Public Function Behind10() As String
    Behind10 = "ok"
    Dim c As New TBehind10_C: Call c.F(1)(2)
End Function
'== TBehind10_C class
Property Get I(x) As Variant
I = Array(1, 2)
End Property
Function F(x) As Object
Set F = Me
End Function
Property Get A() As Variant
A = Array(1, 2)
End Property
'== TBehind11
Option Explicit
Public Function Behind11() As String
    Behind11 = "ok"
    Dim c As New TBehind11_C: Call c.I(1)(0)
End Function
'== TBehind11_C class
Property Get I(x) As Variant
I = Array(1, 2)
End Property
Function F(x) As Object
Set F = Me
End Function
Property Get A() As Variant
A = Array(1, 2)
End Property
'== TBehind12
Option Explicit
Public Function Behind12() As String
    Behind12 = "ok"
    Dim c As New TBehind12_C: Dim x: x = c.I(1)(0)
End Function
'== TBehind12_C class
Property Get I(x) As Variant
I = Array(1, 2)
End Property
Function F(x) As Object
Set F = Me
End Function
Property Get A() As Variant
A = Array(1, 2)
End Property
'== TBehind13
Option Explicit
Public Function Behind13() As String
    Behind13 = "ok"
    Dim c As New TBehind13_C: Dim x: x = c.A(0)
End Function
'== TBehind13_C class
Property Get I(x) As Variant
I = Array(1, 2)
End Property
Function F(x) As Object
Set F = Me
End Function
Property Get A() As Variant
A = Array(1, 2)
End Property
'== TBehind14
Option Explicit
Public Function Behind14() As String
    Behind14 = "ok"
    Dim c As New TBehind14_C: Dim x: x = c.A()(0)
End Function
'== TBehind14_C class
Property Get I(x) As Variant
I = Array(1, 2)
End Property
Function F(x) As Object
Set F = Me
End Function
Property Get A() As Variant
A = Array(1, 2)
End Property
'== TBehind15
Option Explicit
Public Function Behind15() As String
    Behind15 = "ok"
    Dim c As New TBehind15_C: Dim x: x = (c.A)(0)
End Function
'== TBehind15_C class
Property Get I(x) As Variant
I = Array(1, 2)
End Property
Function F(x) As Object
Set F = Me
End Function
Property Get A() As Variant
A = Array(1, 2)
End Property
'== TBehind16
Option Explicit
Public Function Behind16() As String
    Behind16 = "ok"
    Dim c As New TBehind16_C: Dim x: x = c.I (1) (0)
End Function
'== TBehind16_C class
Property Get I(x) As Variant
I = Array(1, 2)
End Property
Function F(x) As Object
Set F = Me
End Function
Property Get A() As Variant
A = Array(1, 2)
End Property
'== TBehind17
Option Explicit
Public Function Behind17() As String
    Behind17 = "ok"
    P (1)(2)
End Function
Sub P(x As Variant): End Sub
'== TBehind18
Option Explicit
Public Function Behind18() As String
    Behind18 = "ok"
    P(1)(2)
End Function
Sub P(x As Variant): End Sub
'== TBehind19
Option Explicit
Public Function Behind19() As String
    Behind19 = "ok"
    P(1) (2)
End Function
Sub P(x As Variant): End Sub
'== TBehind20
Option Explicit
Public Function Behind20() As String
    Behind20 = "ok"
    P (1) (2)
End Function
Sub P(x As Variant): End Sub
'== TBehind21
Option Explicit
Public Function Behind21() As String
    Behind21 = "ok"
    Call P(1)(2)
End Function
Sub P(x As Variant): End Sub
'== TBehind22
Option Explicit
Public Function Behind22() As String
    Behind22 = "ok"
    Dim k As New Collection: k.Add 5: k(1)(2)
End Function
Sub P(x As Variant): End Sub
'== TBehind23
Option Explicit
Public Function Behind23() As String
    Behind23 = "ok"
    Dim k As New Collection: k.Add 5: k.Item(1)(2)
End Function
Sub P(x As Variant): End Sub
'== TBehind24
Option Explicit
Public Function Behind24() As String
    Behind24 = "ok"
    Dim k As New Collection: k.Add 5: k.Item (1)(2)
End Function
Sub P(x As Variant): End Sub
'== TPrint1
Option Explicit
Public Function Print1() As String
    Print1 = "ok"
    Dim o As Object: Set o = New Collection: o.Print 5
End Function
'== TPrint2
Option Explicit
Public Function Print2() As String
    Print2 = "ok"
    Dim o As Object: Set o = New Collection: o.Print
End Function
'== TPrint3
Option Explicit
Public Function Print3() As String
    Print3 = "ok"
    Dim o As Object: Set o = New Collection: o.Print 5; 6
End Function
'== TPrint4
Option Explicit
Public Function Print4() As String
    Print4 = "ok"
    Dim o As Object: Set o = New Collection: o.Print = 5
End Function
'== TPrint5
Option Explicit
Public Function Print5() As String
    Print5 = "ok"
    Dim o As Object: Set o = New Collection: o.Print (5)
End Function
'== TPrint6
Option Explicit
Public Function Print6() As String
    Print6 = "ok"
    Dim o As Object, x: Set o = New Collection: x = o.Print
End Function
'== TPrint7
Option Explicit
Public Function Print7() As String
    Print7 = "ok"
    Dim o As Object, x: Set o = New Collection: x = o.Print(5)
End Function
'== TPrint8
Option Explicit
Public Function Print8() As String
    Print8 = "ok"
    Dim o As Object: Set o = New Collection: o.Print(5) = 6
End Function
'== TPrint9
Option Explicit
Public Function Print9() As String
    Print9 = "ok"
    Dim o As Object: Set o = New Collection: With o: .Print 5: End With
End Function
'== TPrint10
Option Explicit
Public Function Print10() As String
    Print10 = "ok"
    Dim o As Object: Set o = New Collection: With o: .Print 5; 6: End With
End Function
'== TPrint11
Option Explicit
Public Function Print11() As String
    Print11 = "ok"
    Dim o As Object: Set o = New Collection: With o: .Print = 5: End With
End Function
'== TPrint12
Option Explicit
Public Function Print12() As String
    Print12 = "ok"
    Dim o As Object: Set o = New Collection: o.Line (1, 2)-(3, 4)
End Function
'== TPrint13
Option Explicit
Public Function Print13() As String
    Print13 = "ok"
    Dim o As Object: Set o = New Collection: o.Line = 5
End Function
'== TPrint14
Option Explicit
Public Function Print14() As String
    Print14 = "ok"
    Dim o As Object: Set o = New Collection: o.Line (5)
End Function
'== TPrint15
Option Explicit
Public Function Print15() As String
    Print15 = "ok"
    Dim o As Object: Set o = New Collection: o.Line 5, 6
End Function
'== TPrint16
Option Explicit
Public Function Print16() As String
    Print16 = "ok"
    Dim o As Object: Set o = New Collection: o.Circle 5, 6
End Function
'== TPrint17
Option Explicit
Public Function Print17() As String
    Print17 = "ok"
    Dim o As Object: Set o = New Collection: o.Circle (5)
End Function
'== TPrint18
Option Explicit
Public Function Print18() As String
    Print18 = "ok"
    Dim o As Object: Set o = New Collection: o.Circle (5, 6), 7
End Function
'== TPrint19
Option Explicit
Public Function Print19() As String
    Print19 = "ok"
    Dim o As Object: Set o = New Collection: o.PSet = 5
End Function
'== TPrint20
Option Explicit
Public Function Print20() As String
    Print20 = "ok"
    Dim o As Object: Set o = New Collection: o.PSet 5
End Function
'== TPrint21
Option Explicit
Public Function Print21() As String
    Print21 = "ok"
    Dim o As Object: Set o = New Collection: o.Scale = 5
End Function
'== TPrint22
Option Explicit
Public Function Print22() As String
    Print22 = "ok"
    Dim o As Object: Set o = New Collection: o.Scale 5
End Function
'== TPrint23
Option Explicit
Public Function Print23() As String
    Print23 = "ok"
    Dim o As Object: Set o = New Collection: o.Scale (5)
End Function
'== TPrint24
Option Explicit
Public Function Print24() As String
    Print24 = "ok"
    Dim o As Object: Set o = New Collection: o.Scale
End Function
'== TNbsp1
Option Explicit
Public Function Nbsp1() As String
    Nbsp1 = "ok"
    Dim x As Long
End Function
'== TNbsp2
Option Explicit
Public Function Nbsp2() As String
    Nbsp2 = "ok"
    Dim x: x = 5
End Function
'== TNbsp3
Option Explicit
Public Function Nbsp3() As String
    Nbsp3 = "ok"
    Dim x:    x = 5
End Function
'== TNbsp4
Option Explicit
Public Function Nbsp4() As String
    Nbsp4 = "ok"
    Dim  :   = 5
End Function
'== TNbsp5
Option Explicit
Public Function Nbsp5() As String
    Nbsp5 = "ok"
    Dim x: x = 5 
End Function
'== TNbsp6
Option Explicit
Public Function Nbsp6() As String
    Nbsp6 = "ok"
    Dim x: x = 5
End Function
'== TNbsp7
Option Explicit
Public Function Nbsp7() As String
    Nbsp7 = "ok"
    Dim x: x = "a" & "b"
End Function
'== TNbsp8
Option Explicit
Public Function Nbsp8() As String
    Nbsp8 = "ok"
    Dim x: x = 5 ' 
End Function
'== TNbsp9
Option Explicit
Public Function Nbsp9() As String
    Nbsp9 = "ok"
     Dim x: x = 5
End Function
