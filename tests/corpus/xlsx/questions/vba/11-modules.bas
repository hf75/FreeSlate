' Compiled one by one: every module is a program of its own, with those whose names begin with its name and "_".
' What does not compile answers with the words of Excel's message; what does, with "ok".
'== TModule1
Option Explicit
Public Function Module1() As String
    Module1 = "ok"
    RaiseEvent E
End Function
'== TModule2
Option Explicit
Event E()
Public Function Module2() As String
    Module2 = "ok"
End Function
'== TModule3
Option Explicit
Implements Collection
Public Function Module3() As String
    Module3 = "ok"
End Function
'== TModule4
Option Explicit
Public WithEvents x As Collection
Public Function Module4() As String
    Module4 = "ok"
End Function
'== TModule5
Option Explicit
Public Function Module5() As String
    Module5 = "ok"
End Function
Friend Sub F(): End Sub
'== TModule6
Option Explicit
Option Private Module
Public Function Module6() As String
    Module6 = "ok"
End Function
'== TModule7
Option Explicit
Public Function Module7() As String
    Module7 = "ok"
    Dim WithEvents x As Collection
End Function
'== TModule8
Option Explicit
Public Function Module8() As String
    Module8 = "ok"
    Dim x As TModule8_C.T
End Function
'== TModule8_C class
Private Type T
a As Long
End Type
'== TModule9
Option Explicit
Public Function Module9() As String
    Module9 = "ok"
    Dim x As TModule9_C.E
End Function
'== TModule9_C class
Public Enum E
a
End Enum
'== TModule10
Option Explicit
Public Function Module10() As String
    Module10 = "ok"
    Dim x As E
End Function
'== TModule10_C class
Public Enum E
a
End Enum
'== TModule11
Option Explicit
Public Function Module11() As String
    Module11 = "ok"
    Dim x: x = a
End Function
'== TModule11_C class
Public Enum E
a
End Enum
'== TModule12
Option Explicit
Public Function Module12() As String
    Module12 = "ok"
    Dim x: x = TModule12_C.a
End Function
'== TModule12_C class
Public Enum E
a
End Enum
'== TModule13
Option Explicit
Public Function Module13() As String
    Module13 = "ok"
    Dim x: x = TModule13_O.V
End Function
'== TModule13_O
Private V
'== TModule14
Option Explicit
Public Function Module14() As String
    Module14 = "ok"
    Dim x: x = V
End Function
'== TModule14_O
Private V
'== TModule15
Option Explicit
Public Function Module15() As String
    Module15 = "ok"
    Dim x: x = V
End Function
'== TModule15_O
Dim V
'== TModule16
Option Explicit
Public Function Module16() As String
    Module16 = "ok"
    Dim x: x = V
End Function
'== TModule16_O
Global V
'== TModule17
Option Explicit
Public Function Module17() As String
    Module17 = "ok"
    Dim x As T
End Function
'== TModule17_O
Private Type T
a As Long
End Type
'== TModule18
Option Explicit
Public Function Module18() As String
    Module18 = "ok"
    Dim x As T
End Function
'== TModule18_O
Type T
a As Long
End Type
'== TModule19
Option Explicit
Public Function Module19() As String
    Module19 = "ok"
    Dim x As TModule19_O.T
End Function
'== TModule19_O
Type T
a As Long
End Type
'== TModule20
Option Explicit
Public Function Module20() As String
    Module20 = "ok"
    Dim x: x = E.a
End Function
'== TModule20_O
Private Enum E
a
End Enum
'== TModule21
Option Explicit
Public Function Module21() As String
    Module21 = "ok"
    Dim x: x = a
End Function
'== TModule21_O
Enum E
a
End Enum
'== TModule22
Option Explicit
Public Function Module22() As String
    Module22 = "ok"
    Dim x: x = c
End Function
'== TModule22_O
Const c = 1
'== TModule23
Option Explicit
Public Function Module23() As String
    Module23 = "ok"
    Dim x: x = c
End Function
'== TModule23_O
Public Const c = 1
'== TModule24
Option Explicit
Public Function Module24() As String
    Module24 = "ok"
End Function
'== TModule24_O
Dim x As Nope
'== TModule25
Option Explicit
Public Function Module25() As String
    Module25 = "ok"
    Dim x: x = V
End Function
'== TModule25_O
Public V
Dim x As Nope
'== TModule26
Option Explicit
Public Function Module26() As String
    Module26 = "ok"
    Dim x: x = F(1)
End Function
'== TModule26_O
Public Function F(a): End Function
Sub G()
x =
End Sub
'== TModule27
Option Explicit
Public Function Module27() As String
    Module27 = "ok"
    Dim x: x = V
End Function
'== TModule27_O
Public V
Sub G()
x =
End Sub
'== TModule28
Option Explicit
Public Function Module28() As String
    Module28 = "ok"
    Dim x: x = F(1)
End Function
'== TModule28_O
Public Function F(a): End Function
Sub G()
Dim i As Long: Set i = Nothing
End Sub
'== TModule29
Option Explicit
Public Function Module29() As String
    Module29 = "ok"
    Dim x: x = F(1)
End Function
'== TModule29_O
Public Function F(a): Nope: End Function
'== TModule30
Option Explicit
Public Function Module30() As String
    Module30 = "ok"
    Dim x: x = F(1)
End Function
'== TModule30_O
Option Private Module
Public Function F(a): End Function
'== TModule31
Option Explicit
Public Function Module31() As String
    Module31 = "ok"
    Dim x: x = Module31
End Function
'== TModule32
Option Explicit
Public Function Module32() As String
    Module32 = "ok"
    TModule32.Module32
End Function
'== TModule33
Option Explicit
Public Const Cst = 1
Public Function Module33() As String
    Module33 = "ok"
    Dim x: x = VBAProject.TModule33.Cst
End Function
'== TModule34
Option Explicit
Private Const Cst = 1
Public Function Module34() As String
    Module34 = "ok"
    Dim x: x = TModule34.Cst
End Function
'== TModule35
Option Explicit
Private y
Public Function Module35() As String
    Module35 = "ok"
    Dim x: x = TModule35.Module35 & TModule35.y
End Function
