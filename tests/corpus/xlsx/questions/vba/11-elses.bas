' Compiled one by one: every module is a program of its own, with those whose names begin with its name and "_".
' What does not compile answers with the words of Excel's message; what does, with "ok".
'== TElse1
Option Explicit
Public Function Else1() As String
    Dim i As Long
    Else1 = "ok"
    If True Then If False Then Else Else
End Function
'== TElse2
Option Explicit
Public Function Else2() As String
    Dim i As Long
    Else2 = "ok"
    If True Then If False Then Beep Else Else
End Function
'== TElse3
Option Explicit
Public Function Else3() As String
    Dim i As Long
    Else3 = "ok"
    If True Then If False Then Else Beep Else Beep
End Function
'== TElse4
Option Explicit
Public Function Else4() As String
    Dim i As Long
    Else4 = "ok"
    If True Then If False Then Beep Else Beep Else
End Function
'== TElse5
Option Explicit
Public Function Else5() As String
    Dim i As Long
    Else5 = "ok"
    If True Then If False Then Beep Else Beep Else Beep
End Function
'== TElse6
Option Explicit
Public Function Else6() As String
    Dim i As Long
    Else6 = "ok"
    If True Then If False Then Beep Else Beep Else Beep Else Beep
End Function
'== TElse7
Option Explicit
Public Function Else7() As String
    Dim i As Long
    Else7 = "ok"
    If True Then If False Then Beep: Else Beep: Else Beep
End Function
'== TElse8
Option Explicit
Public Function Else8() As String
    Dim i As Long
    Else8 = "ok"
    If True Then If False Then Beep Else Beep: Else Beep
End Function
'== TElse9
Option Explicit
Public Function Else9() As String
    Dim i As Long
    Else9 = "ok"
    If True Then If False Then Beep: Beep Else Beep: Beep Else Beep: Beep
End Function
'== TElse10
Option Explicit
Public Function Else10() As String
    Dim i As Long
    Else10 = "ok"
    If True Then Beep Else If True Then Beep Else Beep
End Function
'== TElse11
Option Explicit
Public Function Else11() As String
    Dim i As Long
    Else11 = "ok"
    If True Then Beep Else If True Then Beep Else Beep Else Beep
End Function
'== TElse12
Option Explicit
Public Function Else12() As String
    Dim i As Long
    Else12 = "ok"
    If True Then Beep Else Beep Else Beep
End Function
'== TElse13
Option Explicit
Public Function Else13() As String
    Dim i As Long
    Else13 = "ok"
    If True Then Beep: If False Then Beep Else Beep Else Beep
End Function
'== TElse14
Option Explicit
Public Function Else14() As String
    Dim i As Long
    Else14 = "ok"
    If True Then If False Then If True Then Beep Else Beep Else Beep Else Beep
End Function
'== TElse15
Option Explicit
Public Function Else15() As String
    Dim i As Long
    Else15 = "ok"
    If True Then If False Then If True Then Beep Else Beep Else Beep Else Beep Else Beep
End Function
'== TElse16
Option Explicit
Public Function Else16() As String
    Dim i As Long
    Else16 = "ok"
    If True Then If False Then 10 Else 10 Else 10
10
End Function
'== TElse17
Option Explicit
Public Function Else17() As String
    Dim i As Long
    Else17 = "ok"
    If True Then If False Then Else: Else Beep
End Function
'== TElse18
Option Explicit
Public Function Else18() As String
    Dim i As Long
    Else18 = "ok"
    If True Then If False Then Else Else Beep
End Function
'== TElse19
Option Explicit
Public Function Else19() As String
    Dim i As Long
    Else19 = "ok"
    If True Then If False Then Beep Else Else Beep
End Function
'== TElse20
Option Explicit
Public Function Else20() As String
    Dim i As Long
    Else20 = "ok"
    If True Then With Err: Beep: End With Else Beep
End Function
'== TElse21
Option Explicit
Public Function Else21() As String
    Dim i As Long
    Else21 = "ok"
    If True Then For i = 1 To 2: Beep: Next Else Beep
End Function
'== TElse22
Option Explicit
Public Function Else22() As String
    Dim i As Long
    Else22 = "ok"
    If True Then If False Then For i = 1 To 2: Beep: Next Else Beep Else Beep
End Function
