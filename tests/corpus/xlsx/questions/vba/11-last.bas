' Compiled one by one: every module is a program of its own, with those whose names begin with its name and "_".
' What does not compile answers with the words of Excel's message; what does, with "ok".
'== TBehind1
Option Explicit
Public Function Behind1() As String
    Behind1 = "ok"
End Function
Sub G(): End Sub
Enum E
a
End Enum
'== TBehind2
Option Explicit
Public Function Behind2() As String
    Behind2 = "ok"
End Function
Sub G(): End Sub
Type T
a As Long
End Type
'== TBehind3
Option Explicit
Public Function Behind3() As String
    Behind3 = "ok"
End Function
Sub G(): End Sub
Private Declare Sub Q Lib "x" ()
'== TBehind4
Option Explicit
Public Function Behind4() As String
    Behind4 = "ok"
End Function
Sub G(): End Sub
DefInt A-B
'== TBehind5
Option Explicit
Public Function Behind5() As String
    Behind5 = "ok"
End Function
Sub G(): End Sub
Public x
'== TBehind6
Option Explicit
Public Function Behind6() As String
    Behind6 = "ok"
End Function
Sub G(): End Sub
Private x
'== TBehind7
Option Explicit
Public Function Behind7() As String
    Behind7 = "ok"
End Function
Sub G(): End Sub
Global x
'== TBehind8
Option Explicit
Public Function Behind8() As String
    Behind8 = "ok"
End Function
Sub G(): End Sub
Implements Collection
'== TBehind9
Option Explicit
Public Function Behind9() As String
    Behind9 = "ok"
End Function
Sub G(): End Sub
Event E()
'== TBehind10
Option Explicit
Public Function Behind10() As String
    Behind10 = "ok"
End Function
Sub G(): End Sub
x = 5
'== TBehind11
Option Explicit
Public Function Behind11() As String
    Behind11 = "ok"
End Function
Sub G(): End Sub
Attribute G.VB_Description = "a"
'== TBehind12
Option Explicit
Public Function Behind12() As String
    Behind12 = "ok"
End Function
Sub G(): End Sub
#If 1 Then
#End If
'== TBehind13
Option Explicit
Public Function Behind13() As String
    Behind13 = "ok"
End Function
Sub G(): End Sub
' a
Rem b
'== TBehind14
Option Explicit
Public Function Behind14() As String
    Behind14 = "ok"
    Dim c As New TBehind14_C
End Function
'== TBehind14_C class
Sub G(): End Sub
Private WithEvents x As TBehind14_D
'== TBehind14_D class
Event E()
'== TBehind15
Option Explicit
Public Function Behind15() As String
    Behind15 = "ok"
    Dim c As New TBehind15_C
End Function
'== TBehind15_C class
Sub G(): End Sub
Public x
'== TBehind16
Option Explicit
Public Function Behind16() As String
    Behind16 = "ok"
    Dim c As New TBehind16_C
End Function
'== TBehind16_C class
Sub G(): End Sub
Enum E
a
End Enum
'== TBehind17
Option Explicit
Public Function Behind17() As String
    Behind17 = "ok"
    Dim c As New TBehind17_C
End Function
'== TBehind17_C class
Sub G(): End Sub
Event E()
Event F()
'== TWord1
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word1() As String
    Word1 = "ok"
    CStr 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord2
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word2() As String
    Word2 = "ok"
    Abs 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord3
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word3() As String
    Word3 = "ok"
    Len 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord4
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word4() As String
    Word4 = "ok"
    Array(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord5
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word5() As String
    Word5 = "ok"
    Array 1
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord6
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word6() As String
    Word6 = "ok"
    Array
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord7
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word7() As String
    Word7 = "ok"
    Abs(5)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord8
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word8() As String
    Word8 = "ok"
    Int 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord9
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word9() As String
    Word9 = "ok"
    CStr(5)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord10
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word10() As String
    Word10 = "ok"
    Len(5)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord11
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word11() As String
    Word11 = "ok"
    Call Abs(5)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord12
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word12() As String
    Word12 = "ok"
    Call CStr(5)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord13
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word13() As String
    Word13 = "ok"
    Dim a(5): LBound a
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord14
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word14() As String
    Word14 = "ok"
    Dim a(5): LBound (a)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord15
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word15() As String
    Word15 = "ok"
    Sgn 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord16
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word16() As String
    Word16 = "ok"
    Call Array(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord17
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word17() As String
    Word17 = "ok"
    Call Len(5)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord18
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word18() As String
    Word18 = "ok"
    Dim a(5): Call UBound(a)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord19
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word19() As String
    Word19 = "ok"
    Fix 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord20
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word20() As String
    Word20 = "ok"
    CDec 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord21
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word21() As String
    Word21 = "ok"
    CVErr 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord22
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word22() As String
    Word22 = "ok"
    CVErr(5)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord23
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word23() As String
    Word23 = "ok"
    Dim x: x = Len(5)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord24
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word24() As String
    Word24 = "ok"
    Dim x: x = Len(5&)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord25
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word25() As String
    Word25 = "ok"
    Dim x: x = Len(One)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord26
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word26() As String
    Word26 = "ok"
    Dim x: x = Len(Vnt)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord27
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word27() As String
    Word27 = "ok"
    Dim x: x = Len(1 + 2)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord28
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word28() As String
    Word28 = "ok"
    Dim c As New Collection, x: x = Len(c.Count)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord29
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word29() As String
    Word29 = "ok"
    Dim x: x = Len(Now)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord30
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word30() As String
    Word30 = "ok"
    Dim x: x = LenB(5)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord31
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word31() As String
    Word31 = "ok"
    Dim x: x = Len(CLng(5))
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord32
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word32() As String
    Word32 = "ok"
    Dim x: x = Len(Timer)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord33
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word33() As String
    Word33 = "ok"
    Dim r As Rec, x: x = Len(r.a)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord34
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word34() As String
    Word34 = "ok"
    Dim a(5) As Long, x: x = Len(a(1))
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord35
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word35() As String
    Word35 = "ok"
    Dim x: x = Len(vbCr)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord36
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word36() As String
    Word36 = "ok"
    Dim x: x = Len(vbYes)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord37
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word37() As String
    Word37 = "ok"
    Const c = 5: Dim x: x = Len(c)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord38
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word38() As String
    Word38 = "ok"
    Dim x: x = Len(#1/1/2000#)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord39
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word39() As String
    Word39 = "ok"
    Dim x: x = Len(True)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord40
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word40() As String
    Word40 = "ok"
    Dim x: x = Len(Nothing)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord41
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word41() As String
    Word41 = "ok"
    Dim x: x = Len(Empty)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord42
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word42() As String
    Word42 = "ok"
    Dim x: x = Len(Null)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord43
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word43() As String
    Word43 = "ok"
    Dim d As Date, x: x = Len(d + 1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord44
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word44() As String
    Word44 = "ok"
    Dim n As Long, x: x = Len((n))
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TWord45
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Word45() As String
    Word45 = "ok"
    Dim n As Long, x: x = Len(-n)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TNest1
Option Compare Binary
Public Function Nest1() As String
    Nest1 = "ok"
    Dim x: x = 1
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If

End Function
'== TNest2
Option Compare Binary
Public Function Nest2() As String
    Nest2 = "ok"
    Dim x: x = 1
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If

End Function
'== TNest3
Option Compare Binary
Public Function Nest3() As String
    Nest3 = "ok"
    Dim x: x = 1
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If

End Function
'== TNest4
Option Compare Binary
Public Function Nest4() As String
    Nest4 = "ok"
    Dim x: x = 1
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If

End Function
'== TNest5
Option Compare Binary
Public Function Nest5() As String
    Nest5 = "ok"
    Dim x: x = 1
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If

End Function
'== TNest6
Option Compare Binary
Public Function Nest6() As String
    Nest6 = "ok"
    Dim x: x = 1
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If

End Function
'== TNest7
Option Compare Binary
Public Function Nest7() As String
    Nest7 = "ok"
    Dim x: x = 1
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    If x Then
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If

End Function
'== TNest8
Option Compare Binary
Public Function Nest8() As String
    Nest8 = "ok"
    Dim x: x = 1
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop

End Function
'== TNest9
Option Compare Binary
Public Function Nest9() As String
    Nest9 = "ok"
    Dim x: x = 1
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop

End Function
'== TNest10
Option Compare Binary
Public Function Nest10() As String
    Nest10 = "ok"
    Dim x: x = 1
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop

End Function
'== TNest11
Option Compare Binary
Public Function Nest11() As String
    Nest11 = "ok"
    Dim x: x = 1
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop

End Function
'== TNest12
Option Compare Binary
Public Function Nest12() As String
    Nest12 = "ok"
    Dim x: x = 1
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Do Until x
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop
    Loop

End Function
'== TNest13
Option Compare Binary
Public Function Nest13() As String
    Nest13 = "ok"
    Dim c As New Collection
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With

End Function
'== TNest14
Option Compare Binary
Public Function Nest14() As String
    Nest14 = "ok"
    Dim c As New Collection
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With

End Function
'== TNest15
Option Compare Binary
Public Function Nest15() As String
    Nest15 = "ok"
    Dim c As New Collection
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    With c
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With
    End With

End Function
'== TNest16
Option Compare Binary
Public Function Nest16() As String
    Nest16 = "ok"
    Dim x
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select

End Function
'== TNest17
Option Compare Binary
Public Function Nest17() As String
    Nest17 = "ok"
    Dim x
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    Select Case x
    Case 5
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select
    End Select

End Function
'== TNest18
Option Compare Binary
Public Function Nest18() As String
    Nest18 = "ok"
    For i0 = 1 To 1
    For i1 = 1 To 1
    For i2 = 1 To 1
    For i3 = 1 To 1
    For i4 = 1 To 1
    For i5 = 1 To 1
    For i6 = 1 To 1
    For i7 = 1 To 1
    For i8 = 1 To 1
    For i9 = 1 To 1
    For i10 = 1 To 1
    For i11 = 1 To 1
    For i12 = 1 To 1
    For i13 = 1 To 1
    For i14 = 1 To 1
    For i15 = 1 To 1
    For i16 = 1 To 1
    For i17 = 1 To 1
    For i18 = 1 To 1
    For i19 = 1 To 1
    For i20 = 1 To 1
    For i21 = 1 To 1
    For i22 = 1 To 1
    For i23 = 1 To 1
    For i24 = 1 To 1
    For i25 = 1 To 1
    For i26 = 1 To 1
    For i27 = 1 To 1
    For i28 = 1 To 1
    For i29 = 1 To 1
    For i30 = 1 To 1
    For i31 = 1 To 1
    For i32 = 1 To 1
    For i33 = 1 To 1
    For i34 = 1 To 1
    For i35 = 1 To 1
    For i36 = 1 To 1
    For i37 = 1 To 1
    For i38 = 1 To 1
    For i39 = 1 To 1
    For i40 = 1 To 1
    For i41 = 1 To 1
    For i42 = 1 To 1
    For i43 = 1 To 1
    For i44 = 1 To 1
    For i45 = 1 To 1
    For i46 = 1 To 1
    For i47 = 1 To 1
    For i48 = 1 To 1
    For i49 = 1 To 1
    For i50 = 1 To 1
    For i51 = 1 To 1
    For i52 = 1 To 1
    For i53 = 1 To 1
    For i54 = 1 To 1
    For i55 = 1 To 1
    For i56 = 1 To 1
    For i57 = 1 To 1
    For i58 = 1 To 1
    For i59 = 1 To 1
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next

End Function
'== TNest19
Option Compare Binary
Public Function Nest19() As String
    Nest19 = "ok"
    For i0 = 1 To 1
    For i1 = 1 To 1
    For i2 = 1 To 1
    For i3 = 1 To 1
    For i4 = 1 To 1
    For i5 = 1 To 1
    For i6 = 1 To 1
    For i7 = 1 To 1
    For i8 = 1 To 1
    For i9 = 1 To 1
    For i10 = 1 To 1
    For i11 = 1 To 1
    For i12 = 1 To 1
    For i13 = 1 To 1
    For i14 = 1 To 1
    For i15 = 1 To 1
    For i16 = 1 To 1
    For i17 = 1 To 1
    For i18 = 1 To 1
    For i19 = 1 To 1
    For i20 = 1 To 1
    For i21 = 1 To 1
    For i22 = 1 To 1
    For i23 = 1 To 1
    For i24 = 1 To 1
    For i25 = 1 To 1
    For i26 = 1 To 1
    For i27 = 1 To 1
    For i28 = 1 To 1
    For i29 = 1 To 1
    For i30 = 1 To 1
    For i31 = 1 To 1
    For i32 = 1 To 1
    For i33 = 1 To 1
    For i34 = 1 To 1
    For i35 = 1 To 1
    For i36 = 1 To 1
    For i37 = 1 To 1
    For i38 = 1 To 1
    For i39 = 1 To 1
    For i40 = 1 To 1
    For i41 = 1 To 1
    For i42 = 1 To 1
    For i43 = 1 To 1
    For i44 = 1 To 1
    For i45 = 1 To 1
    For i46 = 1 To 1
    For i47 = 1 To 1
    For i48 = 1 To 1
    For i49 = 1 To 1
    For i50 = 1 To 1
    For i51 = 1 To 1
    For i52 = 1 To 1
    For i53 = 1 To 1
    For i54 = 1 To 1
    For i55 = 1 To 1
    For i56 = 1 To 1
    For i57 = 1 To 1
    For i58 = 1 To 1
    For i59 = 1 To 1
    For i60 = 1 To 1
    For i61 = 1 To 1
    For i62 = 1 To 1
    For i63 = 1 To 1
    For i64 = 1 To 1
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next

End Function
'== TNest20
Option Compare Binary
Public Function Nest20() As String
    Nest20 = "ok"
    For i0 = 1 To 1
    For i1 = 1 To 1
    For i2 = 1 To 1
    For i3 = 1 To 1
    For i4 = 1 To 1
    For i5 = 1 To 1
    For i6 = 1 To 1
    For i7 = 1 To 1
    For i8 = 1 To 1
    For i9 = 1 To 1
    For i10 = 1 To 1
    For i11 = 1 To 1
    For i12 = 1 To 1
    For i13 = 1 To 1
    For i14 = 1 To 1
    For i15 = 1 To 1
    For i16 = 1 To 1
    For i17 = 1 To 1
    For i18 = 1 To 1
    For i19 = 1 To 1
    For i20 = 1 To 1
    For i21 = 1 To 1
    For i22 = 1 To 1
    For i23 = 1 To 1
    For i24 = 1 To 1
    For i25 = 1 To 1
    For i26 = 1 To 1
    For i27 = 1 To 1
    For i28 = 1 To 1
    For i29 = 1 To 1
    For i30 = 1 To 1
    For i31 = 1 To 1
    For i32 = 1 To 1
    For i33 = 1 To 1
    For i34 = 1 To 1
    For i35 = 1 To 1
    For i36 = 1 To 1
    For i37 = 1 To 1
    For i38 = 1 To 1
    For i39 = 1 To 1
    For i40 = 1 To 1
    For i41 = 1 To 1
    For i42 = 1 To 1
    For i43 = 1 To 1
    For i44 = 1 To 1
    For i45 = 1 To 1
    For i46 = 1 To 1
    For i47 = 1 To 1
    For i48 = 1 To 1
    For i49 = 1 To 1
    For i50 = 1 To 1
    For i51 = 1 To 1
    For i52 = 1 To 1
    For i53 = 1 To 1
    For i54 = 1 To 1
    For i55 = 1 To 1
    For i56 = 1 To 1
    For i57 = 1 To 1
    For i58 = 1 To 1
    For i59 = 1 To 1
    For i60 = 1 To 1
    For i61 = 1 To 1
    For i62 = 1 To 1
    For i63 = 1 To 1
    For i64 = 1 To 1
    For i65 = 1 To 1
    For i66 = 1 To 1
    For i67 = 1 To 1
    For i68 = 1 To 1
    For i69 = 1 To 1
    For i70 = 1 To 1
    For i71 = 1 To 1
    For i72 = 1 To 1
    For i73 = 1 To 1
    For i74 = 1 To 1
    For i75 = 1 To 1
    For i76 = 1 To 1
    For i77 = 1 To 1
    For i78 = 1 To 1
    For i79 = 1 To 1
    For i80 = 1 To 1
    For i81 = 1 To 1
    For i82 = 1 To 1
    For i83 = 1 To 1
    For i84 = 1 To 1
    For i85 = 1 To 1
    For i86 = 1 To 1
    For i87 = 1 To 1
    For i88 = 1 To 1
    For i89 = 1 To 1
    For i90 = 1 To 1
    For i91 = 1 To 1
    For i92 = 1 To 1
    For i93 = 1 To 1
    For i94 = 1 To 1
    For i95 = 1 To 1
    For i96 = 1 To 1
    For i97 = 1 To 1
    For i98 = 1 To 1
    For i99 = 1 To 1
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next
    Next

End Function
'== TIndex1
Option Explicit
Public Function Index1() As String
    Index1 = "ok"
    Arr1(1) = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TIndex2
Option Explicit
Public Function Index2() As String
    Index2 = "ok"
    Arr1()(1) = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TIndex3
Option Explicit
Public Function Index3() As String
    Index3 = "ok"
    Dim x: x = Arr1()(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TIndex4
Option Explicit
Public Function Index4() As String
    Index4 = "ok"
    Dim x: x = Vnt(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TIndex5
Option Explicit
Public Function Index5() As String
    Index5 = "ok"
    Dim x: x = Vnt()(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TIndex6
Option Explicit
Public Function Index6() As String
    Index6 = "ok"
    Dim x: x = Vnt(1)(2)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TIndex7
Option Explicit
Public Function Index7() As String
    Index7 = "ok"
    Dim c As New TIndex7_C, x: If 0 Then x = c.A(1)
End Function
'== TIndex7_C class
Property Get A() As Long()
End Property
'== TIndex8
Option Explicit
Public Function Index8() As String
    Index8 = "ok"
    Dim c As New TIndex8_C, x: If 0 Then x = c.A()(1)
End Function
'== TIndex8_C class
Property Get A() As Long()
End Property
'== TIndex9
Option Explicit
Public Function Index9() As String
    Index9 = "ok"
    Dim c As New TIndex9_C: If 0 Then c.A(1) = 5
End Function
'== TIndex9_C class
Property Get A() As Long()
End Property
'== TIndex10
Option Explicit
Public Function Index10() As String
    Index10 = "ok"
    Dim c As New TIndex10_C, x: x = c.A(1)
End Function
'== TIndex10_C class
Property Get A(): A = Array(1, 2): End Property
'== TIndex11
Option Explicit
Public Function Index11() As String
    Index11 = "ok"
    Dim c As New TIndex11_C, x: x = c.A()(1)
End Function
'== TIndex11_C class
Property Get A(): A = Array(1, 2): End Property
'== TIndex12
Option Explicit
Public Function Index12() As String
    Index12 = "ok"
    Dim c As Object, x: Set c = New TIndex12_C: x = c.A(1)
End Function
'== TIndex12_C class
Property Get A(): A = Array(1, 2): End Property
'== TIndex13
Option Explicit
Public Function Index13() As String
    Index13 = "ok"
    Dim c As New TIndex13_C, x: x = c.A(1)
End Function
'== TIndex13_C class
Function A(): A = Array(1, 2): End Function
'== TIndex14
Option Explicit
Public Function Index14() As String
    Index14 = "ok"
    Dim c As Object, x: Set c = New TIndex14_C: x = c.A(1)
End Function
'== TIndex14_C class
Function A(): A = Array(1, 2): End Function
'== TIndex15
Option Explicit
Public Function Index15() As String
    Index15 = "ok"
    Dim c As New TIndex15_C, x: c.A = Array(1, 2): x = c.A(1)
End Function
'== TIndex15_C class
Public A
'== TIndex16
Option Explicit
Public Function Index16() As String
    Index16 = "ok"
    Dim c As Object, x: Set c = New TIndex16_C: c.A = Array(1, 2): x = c.A(1)
End Function
'== TIndex16_C class
Public A
'== TIndex17
Option Explicit
Public Function Index17() As String
    Index17 = "ok"
    Dim c As New TIndex17_C: c.A = Array(1, 2): c.A(1) = 5: If c.A(1) <> 5 Then Error 1000
End Function
'== TIndex17_C class
Public A
'== TIndex18
Option Explicit
Public Function Index18() As String
    Index18 = "ok"
    Dim c As Object: Set c = New TIndex18_C: c.A = Array(1, 2): c.A(1) = 5: If c.A(1) <> 5 Then Error 1000
End Function
'== TIndex18_C class
Public A
'== TIndex19
Option Explicit
Public Function Index19() As String
    Index19 = "ok"
    Dim c As New TIndex19_C: Input #1, c.V
End Function
'== TIndex19_C class
Public V
'== TIndex20
Option Explicit
Public Function Index20() As String
    Index20 = "ok"
    Dim c As New TIndex20_C: Input #1, c.V
End Function
'== TIndex20_C class
Public V As Long
'== TIndex21
Option Explicit
Public Function Index21() As String
    Index21 = "ok"
    Dim c As New TIndex21_C: Get #1, , c.V
End Function
'== TIndex21_C class
Public V As Long
'== TIndex22
Option Explicit
Public Function Index22() As String
    Index22 = "ok"
    Dim c As New TIndex22_C: Line Input #1, c.V
End Function
'== TIndex22_C class
Public V As String
'== TIndex23
Option Explicit
Public Function Index23() As String
    Index23 = "ok"
    Dim c As New TIndex23_C: Mid(c.V, 1) = "a"
End Function
'== TIndex23_C class
Public V As String
'== TIndex24
Option Explicit
Public Function Index24() As String
    Index24 = "ok"
    Dim c As New TIndex24_C: LSet c.V = "a"
End Function
'== TIndex24_C class
Public V As String
'== TIndex25
Option Explicit
Public Function Index25() As String
    Index25 = "ok"
    Dim c As New TIndex25_C: For c.V = 1 To 2: Next
End Function
'== TIndex25_C class
Public V As Long
'== TIndex26
Option Explicit
Public Function Index26() As String
    Index26 = "ok"
    Dim c As New TIndex26_C, x: For Each c.V In Array(1): Next
End Function
'== TIndex26_C class
Public V
'== TIndex27
Option Explicit
Public Function Index27() As String
    Index27 = "ok"
    Dim x: x = (New Collection).Count
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TIndex28
Option Explicit
Public Function Index28() As String
    Index28 = "ok"
    Dim x: Set x = (New Collection)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TIndex29
Option Explicit
Public Function Index29() As String
    Index29 = "ok"
    With New Collection: .Add 5: If .Count <> 1 Then Error 1000
    End With
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TIndex30
Option Explicit
Public Function Index30() As String
    Index30 = "ok"
    Dim x: x = [a1].Value
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TIndex31
Option Explicit
Public Function Index31() As String
    Index31 = "ok"
    If 0 Then Sheets(1).x = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TSign21
Option Explicit
Public Function Sign21() As String
    Sign21 = "ok"
    Dim x: x = UCase%("a")
End Function
'== TSign22
Option Explicit
Public Function Sign22() As String
    Sign22 = "ok"
    Dim x: x = UCase$("a")
End Function
'== TSign23
Option Explicit
Public Function Sign23() As String
    Sign23 = "ok"
    Dim x: x = Format%(1)
End Function
'== TSign24
Option Explicit
Public Function Sign24() As String
    Sign24 = "ok"
    Dim x: x = Format$(1)
End Function
'== TSign25
Option Explicit
Public Function Sign25() As String
    Sign25 = "ok"
    Dim x: x = Str%(5)
End Function
'== TSign26
Option Explicit
Public Function Sign26() As String
    Sign26 = "ok"
    Dim x: x = Str$(5)
End Function
'== TSign27
Option Explicit
Public Function Sign27() As String
    Sign27 = "ok"
    Dim x: x = Environ%("x")
End Function
'== TSign28
Option Explicit
Public Function Sign28() As String
    Sign28 = "ok"
    Dim x: x = Environ$("x")
End Function
'== TSign29
Option Explicit
Public Function Sign29() As String
    Sign29 = "ok"
    Dim x: x = Replace%("a", "a", "b")
End Function
'== TSign210
Option Explicit
Public Function Sign210() As String
    Sign210 = "ok"
    Dim x: x = Replace$("a", "a", "b")
End Function
'== TSign211
Option Explicit
Public Function Sign211() As String
    Sign211 = "ok"
    Dim x: x = InStrRev%("a", "a")
End Function
'== TSign212
Option Explicit
Public Function Sign212() As String
    Sign212 = "ok"
    Dim x: x = InStrRev$("a", "a")
End Function
'== TSign213
Option Explicit
Public Function Sign213() As String
    Sign213 = "ok"
    Dim x: x = Val%("5")
End Function
'== TSign214
Option Explicit
Public Function Sign214() As String
    Sign214 = "ok"
    Dim x: x = Val$("5")
End Function
'== TSign215
Option Explicit
Public Function Sign215() As String
    Sign215 = "ok"
    Dim x: x = Year%(5)
End Function
'== TSign216
Option Explicit
Public Function Sign216() As String
    Sign216 = "ok"
    Dim x: x = Year$(5)
End Function
'== TSign217
Option Explicit
Public Function Sign217() As String
    Sign217 = "ok"
    Dim x: x = Round%(5)
End Function
'== TSign218
Option Explicit
Public Function Sign218() As String
    Sign218 = "ok"
    Dim x: x = Round$(5)
End Function
'== TSign219
Option Explicit
Public Function Sign219() As String
    Sign219 = "ok"
    Dim x: x = Choose%(1, 2)
End Function
'== TSign220
Option Explicit
Public Function Sign220() As String
    Sign220 = "ok"
    Dim x: x = Choose$(1, 2)
End Function
'== TSign221
Option Explicit
Public Function Sign221() As String
    Sign221 = "ok"
    Dim x: x = DateSerial%(1, 2, 3)
End Function
'== TSign222
Option Explicit
Public Function Sign222() As String
    Sign222 = "ok"
    Dim x: x = DateSerial$(1, 2, 3)
End Function
'== TSign223
Option Explicit
Public Function Sign223() As String
    Sign223 = "ok"
    Dim x: x = InStr%("a", "a")
End Function
'== TSign224
Option Explicit
Public Function Sign224() As String
    Sign224 = "ok"
    Dim x: x = InStr$("a", "a")
End Function
'== TSign225
Option Explicit
Public Function Sign225() As String
    Sign225 = "ok"
    Dim x: x = InStrB%("a", "a")
End Function
'== TSign226
Option Explicit
Public Function Sign226() As String
    Sign226 = "ok"
    Dim x: x = InStrB$("a", "a")
End Function
'== TSign227
Option Explicit
Public Function Sign227() As String
    Sign227 = "ok"
    Dim x: x = Asc%("a")
End Function
'== TSign228
Option Explicit
Public Function Sign228() As String
    Sign228 = "ok"
    Dim x: x = Asc$("a")
End Function
'== TSign229
Option Explicit
Public Function Sign229() As String
    Sign229 = "ok"
    Dim x: x = Command%
End Function
'== TSign230
Option Explicit
Public Function Sign230() As String
    Sign230 = "ok"
    Dim x: x = Time%
End Function
'== TSign231
Option Explicit
Public Function Sign231() As String
    Sign231 = "ok"
    Dim x: x = Date%
End Function
'== TSign232
Option Explicit
Public Function Sign232() As String
    Sign232 = "ok"
    Dim x: x = StrComp%("a", "a")
End Function
'== TSign233
Option Explicit
Public Function Sign233() As String
    Sign233 = "ok"
    Dim x: x = Val#("5")
End Function
'== TSign234
Option Explicit
Public Function Sign234() As String
    Sign234 = "ok"
    Dim x: x = Sqr#(4)
End Function
'== TSign235
Option Explicit
Public Function Sign235() As String
    Sign235 = "ok"
    Dim x: x = Sqr!(4)
End Function
'== TSign236
Option Explicit
Public Function Sign236() As String
    Sign236 = "ok"
    Dim x: x = AscW%("a")
End Function
'== TSign237
Option Explicit
Public Function Sign237() As String
    Sign237 = "ok"
    Dim x: x = CVar$(5)
End Function
'== TSign238
Option Explicit
Public Function Sign238() As String
    Sign238 = "ok"
    Dim x: x = Choose#(1, 2)
End Function
'== TSign239
Option Explicit
Public Function Sign239() As String
    Sign239 = "ok"
    Dim x: x = InStr#("a", "a")
End Function
'== TSign240
Option Explicit
Public Function Sign240() As String
    Sign240 = "ok"
    Dim x: x = InStr@("a", "a")
End Function
'== TSign241
Option Explicit
Public Function Sign241() As String
    Sign241 = "ok"
    Dim x: x = IIf$(1, 2, 3)
End Function
'== TSign242
Option Explicit
Public Function Sign242() As String
    Sign242 = "ok"
    Dim x: x = TypeName%(5)
End Function
'== TSign243
Option Explicit
Public Function Sign243() As String
    Sign243 = "ok"
    Dim x: x = TypeName$(5)
End Function
'== TSign244
Option Explicit
Public Function Sign244() As String
    Sign244 = "ok"
    Dim x: x = VarType%(5)
End Function
'== TSign245
Option Explicit
Public Function Sign245() As String
    Sign245 = "ok"
    Dim x: x = VarType&(5)
End Function
'== TSign246
Option Explicit
Public Function Sign246() As String
    Sign246 = "ok"
    Dim x: x = IsNull%(5)
End Function
'== TSign247
Option Explicit
Public Function Sign247() As String
    Sign247 = "ok"
    Dim x: x = Split$(5)(0)
End Function
'== TSign248
Option Explicit
Public Function Sign248() As String
    Sign248 = "ok"
    Dim x: x = RGB&(1, 2, 3)
End Function
'== TSign249
Option Explicit
Public Function Sign249() As String
    Sign249 = "ok"
    Dim x: x = RGB%(1, 2, 3)
End Function
'== TSign250
Option Explicit
Public Function Sign250() As String
    Sign250 = "ok"
    Dim x: x = QBColor&(1)
End Function
'== TSign251
Option Explicit
Public Function Sign251() As String
    Sign251 = "ok"
    Dim x: x = Erl&
End Function
'== TSign252
Option Explicit
Public Function Sign252() As String
    Sign252 = "ok"
    Dim x: x = Erl%
End Function
'== TSign253
Option Explicit
Public Function Sign253() As String
    Sign253 = "ok"
    Dim x: x = Err&
End Function
'== TSign254
Option Explicit
Public Function Sign254() As String
    Sign254 = "ok"
    Dim x: x = Err%
End Function
'== TSign255
Option Explicit
Public Function Sign255() As String
    Sign255 = "ok"
    Dim x: x = Error$(5)
End Function
'== TSign256
Option Explicit
Public Function Sign256() As String
    Sign256 = "ok"
    Dim x: x = Error%(5)
End Function
'== TSign257
Option Explicit
Public Function Sign257() As String
    Sign257 = "ok"
    Dim x: x = CurDir%
End Function
'== TSign258
Option Explicit
Public Function Sign258() As String
    Sign258 = "ok"
    Dim x: x = Dir%("x")
End Function
'== TSign259
Option Explicit
Public Function Sign259() As String
    Sign259 = "ok"
    Dim x: x = FileLen%("x")
End Function
'== TSign260
Option Explicit
Public Function Sign260() As String
    Sign260 = "ok"
    Dim x: x = Input%(1, #1)
End Function
'== TSign261
Option Explicit
Public Function Sign261() As String
    Sign261 = "ok"
    Dim x: x = LOF%(1)
End Function
'== TSign262
Option Explicit
Public Function Sign262() As String
    Sign262 = "ok"
    Dim x: x = LOF&(1)
End Function
'== TSign263
Option Explicit
Public Function Sign263() As String
    Sign263 = "ok"
    Dim x: x = Oct%(5)
End Function
'== TSign264
Option Explicit
Public Function Sign264() As String
    Sign264 = "ok"
    Dim x: x = Space%(5)
End Function
'== TSign265
Option Explicit
Public Function Sign265() As String
    Sign265 = "ok"
    Dim x: x = String%(5, "a")
End Function
'== TSign266
Option Explicit
Public Function Sign266() As String
    Sign266 = "ok"
    Dim x: x = Trim%("a")
End Function
'== TSign267
Option Explicit
Public Function Sign267() As String
    Sign267 = "ok"
    Dim x: x = Partition%(1, 2, 3, 4)
End Function
'== TSign268
Option Explicit
Public Function Sign268() As String
    Sign268 = "ok"
    Dim x: x = Partition$(1, 2, 3, 4)
End Function
'== TSign269
Option Explicit
Public Function Sign269() As String
    Sign269 = "ok"
    Dim x: x = MonthName$(5)
End Function
'== TSign270
Option Explicit
Public Function Sign270() As String
    Sign270 = "ok"
    Dim x: x = MonthName%(5)
End Function
'== TSign271
Option Explicit
Public Function Sign271() As String
    Sign271 = "ok"
    Dim x: x = WeekdayName$(5)
End Function
'== TSign272
Option Explicit
Public Function Sign272() As String
    Sign272 = "ok"
    Dim x: x = FormatNumber$(5)
End Function
'== TSign273
Option Explicit
Public Function Sign273() As String
    Sign273 = "ok"
    Dim x: x = FormatNumber%(5)
End Function
'== TSign274
Option Explicit
Public Function Sign274() As String
    Sign274 = "ok"
    Dim x: x = Join$(Array(1))
End Function
'== TSign275
Option Explicit
Public Function Sign275() As String
    Sign275 = "ok"
    Dim x: x = Rnd%
End Function
'== TSign276
Option Explicit
Public Function Sign276() As String
    Sign276 = "ok"
    Dim x: x = Int%(5)
End Function
'== TSign277
Option Explicit
Public Function Sign277() As String
    Sign277 = "ok"
    Dim x: x = Fix#(5)
End Function
'== TSign278
Option Explicit
Public Function Sign278() As String
    Sign278 = "ok"
    Dim x: x = ObjPtr%(Nothing)
End Function
'== TSign279
Option Explicit
Public Function Sign279() As String
    Sign279 = "ok"
    MsgBox% "a"
End Function
'== TSign280
Option Explicit
Public Function Sign280() As String
    Sign280 = "ok"
    MsgBox$ "a"
End Function
'== TSign281
Option Explicit
Public Function Sign281() As String
    Sign281 = "ok"
    Beep$
End Function
'== TSign282
Option Explicit
Public Function Sign282() As String
    Sign282 = "ok"
    Randomize% 5
End Function
'== TSign283
Option Explicit
Public Function Sign283() As String
    Sign283 = "ok"
    Kill$ "x"
End Function
'== TSign284
Option Explicit
Public Function Sign284() As String
    Sign284 = "ok"
    Shell% "x"
End Function
'== TConstant1
Option Explicit
Dim a(Int(2.5))
Public Function Constant1() As String
    Constant1 = "ok"
End Function
'== TConstant2
Option Explicit
Dim a(CInt(5))
Public Function Constant2() As String
    Constant2 = "ok"
End Function
'== TConstant3
Option Explicit
Dim a(Fix(2.5))
Public Function Constant3() As String
    Constant3 = "ok"
End Function
'== TConstant4
Option Explicit
Dim a(Sgn(5))
Public Function Constant4() As String
    Constant4 = "ok"
End Function
'== TConstant5
Option Explicit
Dim a(CLng(5))
Public Function Constant5() As String
    Constant5 = "ok"
End Function
'== TConstant6
Option Explicit
Dim a(CByte(5))
Public Function Constant6() As String
    Constant6 = "ok"
End Function
'== TConstant7
Option Explicit
Dim a(CDbl(5))
Public Function Constant7() As String
    Constant7 = "ok"
End Function
'== TConstant8
Option Explicit
Dim a(CStr(5))
Public Function Constant8() As String
    Constant8 = "ok"
End Function
'== TConstant9
Option Explicit
Dim a(CVar(5))
Public Function Constant9() As String
    Constant9 = "ok"
End Function
'== TConstant10
Option Explicit
Dim a(CDate(5))
Public Function Constant10() As String
    Constant10 = "ok"
End Function
'== TConstant11
Option Explicit
Dim a(LenB("ab"))
Public Function Constant11() As String
    Constant11 = "ok"
End Function
'== TConstant12
Option Explicit
Dim a(Abs(-3) + 1)
Public Function Constant12() As String
    Constant12 = "ok"
End Function
'== TConstant13
Option Explicit
Dim a(UBound(b))
Public Function Constant13() As String
    Constant13 = "ok"
End Function
'== TConstant14
Option Explicit
Dim a(CBool(0) + 1)
Public Function Constant14() As String
    Constant14 = "ok"
End Function
'== TConstant15
Option Explicit
Dim a(Abs(-3, 1))
Public Function Constant15() As String
    Constant15 = "ok"
End Function
'== TConstant16
Option Explicit
Dim a(Abs)
Public Function Constant16() As String
    Constant16 = "ok"
End Function
'== TConstant17
Option Explicit
Dim a(CSng(5))
Public Function Constant17() As String
    Constant17 = "ok"
End Function
'== TConstant18
Option Explicit
Dim a(CCur(5))
Public Function Constant18() As String
    Constant18 = "ok"
End Function
'== TConstant19
Option Explicit
Dim a(CDec(5))
Public Function Constant19() As String
    Constant19 = "ok"
End Function
'== TConstant20
Option Explicit
Dim a(Val("5"))
Public Function Constant20() As String
    Constant20 = "ok"
End Function
'== TConstant21
Option Explicit
Dim a(RGB(1, 0, 0))
Public Function Constant21() As String
    Constant21 = "ok"
End Function
'== TConstant22
Option Explicit
Dim a(Array(1)(0))
Public Function Constant22() As String
    Constant22 = "ok"
End Function
'== TConstant23
Option Explicit
Dim a(Abs(Len("abc")))
Public Function Constant23() As String
    Constant23 = "ok"
End Function
'== TConstant24
Option Explicit
Dim a(vbYes)
Public Function Constant24() As String
    Constant24 = "ok"
End Function
'== TConstant25
Option Explicit
Dim a(CLngLng(5))
Public Function Constant25() As String
    Constant25 = "ok"
End Function
'== TConstant26
Option Explicit
Dim a(CLngPtr(5))
Public Function Constant26() As String
    Constant26 = "ok"
End Function
'== TConstant27
Option Explicit
Public Function Constant27() As String
    Constant27 = "ok"
    Const c = Abs(5)
End Function
'== TConstant28
Option Explicit
Public Function Constant28() As String
    Constant28 = "ok"
    Const c = CInt(5)
End Function
'== TConstant29
Option Explicit
Public Function Constant29() As String
    Constant29 = "ok"
    Const c = Len("a")
End Function
'== TConstant30
Option Explicit
Public Function Constant30() As String
    Constant30 = "ok"
    Const c = Int(5.5)
End Function
'== TConstant31
Option Explicit
Public Function Constant31() As String
    Constant31 = "ok"
    Dim s As String * Len("abc")
End Function
'== TConstant32
Option Explicit
Public Function Constant32() As String
    Constant32 = "ok"
    Dim a(Abs(-3)) As Long
End Function
'== TConstant33
Option Explicit
Public Function Constant33() As String
    Constant33 = "ok"
    ReDim a(Abs(-3)) As Long
End Function
'== TConstant34
Option Explicit
Enum E
a = Abs(5)
End Enum
Public Function Constant34() As String
    Constant34 = "ok"
End Function
'== TConstant35
Option Explicit
Enum E
a = Len("abc")
End Enum
Public Function Constant35() As String
    Constant35 = "ok"
End Function
'== TConstant36
Option Explicit
Public Function Constant36() As String
    Constant36 = "ok"
End Function
Sub F(Optional x = Abs(5)): End Sub
'== TConstant37
Option Explicit
Enum E
a = 2147483647
b
End Enum
Public Function Constant37() As String
    Constant37 = "ok"
End Function
'== TConstant38
Option Explicit
Enum E
a = 2147483647
b
End Enum
Public Function Constant38() As String
    Constant38 = "ok"
    Dim x: x = b: If x <> -2147483648# Then Error 1000
End Function
'== TConstant39
Option Explicit
Enum E
a = 2147483648
End Enum
Public Function Constant39() As String
    Constant39 = "ok"
End Function
'== TConstant40
Option Explicit
Enum E
a = 2.5
End Enum
Public Function Constant40() As String
    Constant40 = "ok"
End Function
'== TConstant41
Option Explicit
Enum E
a = "5"
End Enum
Public Function Constant41() As String
    Constant41 = "ok"
End Function
'== TConstant42
Option Explicit
Enum E
a = "x"
End Enum
Public Function Constant42() As String
    Constant42 = "ok"
End Function
'== TConstant43
Option Explicit
Enum E
a = Null
End Enum
Public Function Constant43() As String
    Constant43 = "ok"
End Function
'== TConstant44
Option Explicit
Enum E
a = True
End Enum
Public Function Constant44() As String
    Constant44 = "ok"
End Function
'== TConstant45
Option Explicit
Public Function Constant45() As String
    Constant45 = "ok"
    Const c = 1 / 0
End Function
'== TConstant46
Option Explicit
Public Function Constant46() As String
    Constant46 = "ok"
    Const c = 32767 + 1
End Function
'== TConstant47
Option Explicit
Public Function Constant47() As String
    Constant47 = "ok"
    Const c As Integer = 40000
End Function
'== TConstant48
Option Explicit
Public Function Constant48() As String
    Constant48 = "ok"
    Const c As Byte = -1
End Function
'== TConstant49
Option Explicit
Public Function Constant49() As String
    Constant49 = "ok"
    Const c = "a" + 1
End Function
'== TConstant50
Option Explicit
Public Function Constant50() As String
    Constant50 = "ok"
    Const c = 1 = 1
End Function
'== TConstant51
Option Explicit
Public Function Constant51() As String
    Constant51 = "ok"
    Const c = Null
End Function
'== TConstant52
Option Explicit
Public Function Constant52() As String
    Constant52 = "ok"
    Const c = Empty
End Function
'== TConstant53
Option Explicit
Public Function Constant53() As String
    Constant53 = "ok"
    Const c = Nothing
End Function
'== TConstant54
Option Explicit
Public Function Constant54() As String
    Constant54 = "ok"
    Const c As Object = Nothing
End Function
'== TConstant55
Option Explicit
Public Function Constant55() As String
    Constant55 = "ok"
    Const c = 2 ^ 3
End Function
'== TConstant56
Option Explicit
Public Function Constant56() As String
    Constant56 = "ok"
    Const c = 5 \ 2 Mod 2
End Function
'== TConstant57
Option Explicit
Public Function Constant57() As String
    Constant57 = "ok"
    Const c = 5 Like 5
End Function
'== TConstant58
Option Explicit
Public Function Constant58() As String
    Constant58 = "ok"
    Const c = "a" Like "a"
End Function
'== TConstant59
Option Explicit
Public Function Constant59() As String
    Constant59 = "ok"
    Const c = "a" Is "a"
End Function
'== TConstant60
Option Explicit
Public Function Constant60() As String
    Constant60 = "ok"
    Const c As Variant = 5
End Function
'== TConstant61
Option Explicit
Public Function Constant61() As String
    Constant61 = "ok"
    Const c As String * 5 = "a"
End Function
'== TConstant62
Option Explicit
Public Function Constant62() As String
    Constant62 = "ok"
    Const c$ = 5
End Function
'== TRest1
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest1() As String
    Rest1 = "ok"
    Dim a: Dim x: x = Not a
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest2
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest2() As String
    Rest2 = "ok"
    Dim a(): Dim x: x = Not a
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest3
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest3() As String
    Rest3 = "ok"
    Dim a() As Long: Dim x: x = Not a
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest4
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest4() As String
    Rest4 = "ok"
    Dim a(2) As Long: Dim x: x = Not a
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest5
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest5() As String
    Rest5 = "ok"
    Dim a() As String: Dim x: x = Not a
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest6
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest6() As String
    Rest6 = "ok"
    Dim a() As Long: Dim x: x = Not Not a
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest7
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest7() As String
    Rest7 = "ok"
    Dim a() As Long: Dim x: x = -a
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest8
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest8() As String
    Rest8 = "ok"
    Dim a() As Long: Dim x: x = a = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest9
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest9() As String
    Rest9 = "ok"
    Dim a() As Long: If a Then Stop
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest10
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest10() As String
    Rest10 = "ok"
    Dim a() As Long: If Not a Then x = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest11
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest11() As String
    Rest11 = "ok"
    Dim a() As Long, n As Long: n = Not a
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest12
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest12() As String
    Rest12 = "ok"
    Dim a() As Long, n As LongPtr: n = Not a
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest13
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest13() As String
    Rest13 = "ok"
    Dim a() As Collection: Dim x: x = Not a
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest14
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest14() As String
    Rest14 = "ok"
    Dim a() As Rec: Dim x: x = Not a
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest15
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest15() As String
    Rest15 = "ok"
    Dim x: x = Not Array(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest16
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest16() As String
    Rest16 = "ok"
    Dim x: x = Not Arr1
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest17
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest17() As String
    Rest17 = "ok"
    Dim x: x = Not Nothing
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest18
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest18() As String
    Rest18 = "ok"
    Dim o As Object, x: x = Not o
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest19
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest19() As String
    Rest19 = "ok"
    With 5
    End With
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest20
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest20() As String
    Rest20 = "ok"
    With "a"
    End With
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest21
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest21() As String
    Rest21 = "ok"
    Dim n As Long: With n
    End With
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest22
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest22() As String
    Rest22 = "ok"
    Dim v: With v
    End With
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest23
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest23() As String
    Rest23 = "ok"
    Dim a(5): With a
    End With
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest24
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest24() As String
    Rest24 = "ok"
    With Nothing
    End With
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest25
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest25() As String
    Rest25 = "ok"
    With Array(1)
    End With
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest26
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest26() As String
    Rest26 = "ok"
    Dim v: With v
    .x = 5
    End With
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest27
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest27() As String
    Rest27 = "ok"
    Dim r As Rec: With r
    .a = 5
    End With
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest28
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest28() As String
    Rest28 = "ok"
    Dim r(5) As Rec: With r(1)
    .a = 5
    End With
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest29
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest29() As String
    Rest29 = "ok"
    With One
    End With
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest30
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest30() As String
    Rest30 = "ok"
    With Vnt
    End With
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest31
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest31() As String
    Rest31 = "ok"
    With Me
    End With
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest32
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest32() As String
    Rest32 = "ok"
    Dim x: x = TypeOf 5 Is Object
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest33
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest33() As String
    Rest33 = "ok"
    Dim v: Dim x: x = TypeOf v Is Object
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest34
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest34() As String
    Rest34 = "ok"
    Dim n As Long, x: x = TypeOf n Is Object
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest35
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest35() As String
    Rest35 = "ok"
    Dim r As Rec, x: x = TypeOf r Is Rec
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest36
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest36() As String
    Rest36 = "ok"
    Dim a(5), x: x = TypeOf a Is Object
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest37
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest37() As String
    Rest37 = "ok"
    Dim o As Object, x: x = TypeOf o Is Nope
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest38
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest38() As String
    Rest38 = "ok"
    Dim o As Object, x: x = TypeOf o Is Long
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest39
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest39() As String
    Rest39 = "ok"
    Dim o As Object, x: x = TypeOf o Is Rec
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest40
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest40() As String
    Rest40 = "ok"
    Dim c As New Collection, x: x = TypeOf c Is VBA.Collection
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest41
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest41() As String
    Rest41 = "ok"
    Dim c As New Collection, x: x = TypeOf c Is IUnknown
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest42
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest42() As String
    Rest42 = "ok"
    Dim x: x = TypeOf Me Is Object
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest43
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest43() As String
    Rest43 = "ok"
    Dim x: x = TypeOf New Collection Is Object
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
'== TRest44
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Rest44() As String
    Rest44 = "ok"
    Dim x: x = TypeOf Nothing Is Object
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Arr1() As Long(): End Function
