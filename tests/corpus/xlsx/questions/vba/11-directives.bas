' Compiled one by one: every module is a program of its own, with those whose names begin with its name and "_".
' What does not compile answers with the words of Excel's message; what does, with "ok".
'== TCompile1
Option Explicit
Public Function Compile1() As String
    Compile1 = "ok"
#If 1 Then
End Function
'== TCompile2
Option Explicit
Public Function Compile2() As String
    Compile2 = "ok"
#Else
End Function
'== TCompile3
Option Explicit
Public Function Compile3() As String
    Compile3 = "ok"
#End If
End Function
'== TCompile4
Option Explicit
Public Function Compile4() As String
    Compile4 = "ok"
#If 1
#End If
End Function
'== TCompile5
Option Explicit
Public Function Compile5() As String
    Compile5 = "ok"
#If 1 Then x
#End If
End Function
'== TCompile6
Option Explicit
Public Function Compile6() As String
    Compile6 = "ok"
#ElseIf 1 Then
End Function
'== TCompile7
Option Explicit
Public Function Compile7() As String
    Compile7 = "ok"
#If 0 Then
    x = = 5
#End If
End Function
'== TCompile8
Option Explicit
Public Function Compile8() As String
    Compile8 = "ok"
#If 0 Then
#Nope
#End If
End Function
'== TCompile9
Option Explicit
Public Function Compile9() As String
    Compile9 = "ok"
#If 0 Then
    §§ "
#End If
End Function
'== TCompile10
Option Explicit
Public Function Compile10() As String
    Compile10 = "ok"
#If Nope Then
    x =
#End If
End Function
'== TCompile11
Option Explicit
Public Function Compile11() As String
    Compile11 = "ok"
#If Len("a") Then
#End If
End Function
'== TCompile12
Option Explicit
Public Function Compile12() As String
    Compile12 = "ok"
#If "a" Then
#End If
End Function
'== TCompile13
Option Explicit
Public Function Compile13() As String
    Compile13 = "ok"
#If 1 / 0 Then
#End If
End Function
'== TCompile14
Option Explicit
Public Function Compile14() As String
    Compile14 = "ok"
#If 1 +Then
#End If
End Function
'== TCompile15
Option Explicit
Public Function Compile15() As String
    Compile15 = "ok"
#If 1 Then
#Else
#Else
#End If
End Function
'== TCompile16
Option Explicit
Public Function Compile16() As String
    Compile16 = "ok"
#If 1 Then
#Else
#ElseIf 1 Then
#End If
End Function
'== TCompile17
Option Explicit
Public Function Compile17() As String
    Compile17 = "ok"
#Const a = 5
#If a = 5 Then
#Else
    x =
#End If
End Function
'== TCompile18
Option Explicit
Public Function Compile18() As String
    Compile18 = "ok"
#Const a
End Function
'== TCompile19
Option Explicit
Public Function Compile19() As String
    Compile19 = "ok"
#Const a = Nope
#If a = 0 Then
#Else
    x =
#End If
End Function
'== TCompile20
Option Explicit
Public Function Compile20() As String
    Compile20 = "ok"
#Const a = "x" & 5
#If a = "x5" Then
#Else
    x =
#End If
End Function
'== TCompile21
Option Explicit
Public Function Compile21() As String
    Compile21 = "ok"
#Const a = Len("a")
End Function
'== TCompile22
Option Explicit
Public Function Compile22() As String
    Compile22 = "ok"
#Const a = CInt(5)
#If a = 5 Then
#Else
    x =
#End If
End Function
'== TCompile23
Option Explicit
Public Function Compile23() As String
    Compile23 = "ok"
#Const a = Int(5.5)
#If a = 5 Then
#Else
    x =
#End If
End Function
'== TCompile24
Option Explicit
Public Function Compile24() As String
    Compile24 = "ok"
#Const a = Abs(-5)
End Function
'== TCompile25
Option Explicit
Public Function Compile25() As String
    Compile25 = "ok"
#Const a = LenB("a")
End Function
'== TCompile26
Option Explicit
Public Function Compile26() As String
    Compile26 = "ok"
#Const a = InStr(1, "abc", "b")
End Function
'== TCompile27
Option Explicit
Public Function Compile27() As String
    Compile27 = "ok"
#Const a = CStr(5)
End Function
'== TCompile28
Option Explicit
Public Function Compile28() As String
    Compile28 = "ok"
#Const a = CVar(5)
End Function
'== TCompile29
Option Explicit
Public Function Compile29() As String
    Compile29 = "ok"
#Const a = CDate(5)
End Function
'== TCompile30
Option Explicit
Public Function Compile30() As String
    Compile30 = "ok"
#Const a = 5 Like 5
End Function
'== TCompile31
Option Explicit
Public Function Compile31() As String
    Compile31 = "ok"
#Const a = 5 Is 5
End Function
'== TCompile32
Option Explicit
Public Function Compile32() As String
    Compile32 = "ok"
#Const a = Nothing
End Function
'== TCompile33
Option Explicit
Public Function Compile33() As String
    Compile33 = "ok"
#Const a = Null
End Function
'== TCompile34
Option Explicit
Public Function Compile34() As String
    Compile34 = "ok"
#Const a = Empty
End Function
'== TCompile35
Option Explicit
Public Function Compile35() As String
    Compile35 = "ok"
#Const a = #1/2/2000#
End Function
'== TCompile36
Option Explicit
Public Function Compile36() As String
    Compile36 = "ok"
#Const a = vbYes
End Function
'== TCompile37
Option Explicit
Public Function Compile37() As String
    Compile37 = "ok"
#Const 5 = 5
End Function
'== TCompile38
Option Explicit
Public Function Compile38() As String
    Compile38 = "ok"
#Const a = 5
#Const a = 6
End Function
'== TCompile39
Option Explicit
Public Function Compile39() As String
    Compile39 = "ok"
#Const a = a
End Function
'== TCompile40
Option Explicit
Public Function Compile40() As String
    Compile40 = "ok"
#Nope
End Function
'== TCompile41
Option Explicit
Public Function Compile41() As String
    Compile41 = "ok"
#
End Function
'== TCompile42
Option Explicit
Public Function Compile42() As String
    Compile42 = "ok"
# If 1 Then
# End If
End Function
'== TCompile43
Option Explicit
Public Function Compile43() As String
    Compile43 = "ok"
#If 1 Then: #End If
End Function
'== TCompile44
Option Explicit
Public Function Compile44() As String
    Compile44 = "ok"
#If 1 Then ' x
#End If ' y
End Function
'== TCompile45
Option Explicit
Public Function Compile45() As String
    Compile45 = "ok"
#If Win64 Then
#Else
    x =
#End If
End Function
'== TCompile46
Option Explicit
Public Function Compile46() As String
    Compile46 = "ok"
#If VBA7 And Win64 Then
#Else
    x =
#End If
End Function
'== TCompile47
Option Explicit
Public Function Compile47() As String
    Compile47 = "ok"
#If Mac Then
    x =
#End If
End Function
'== TCompile48
Option Explicit
Public Function Compile48() As String
    Compile48 = "ok"
    If True Then
#If 1 Then
    End If
#Else
    End If
#End If
End Function
'== TCompile49
Option Explicit
Public Function Compile49() As String
    Compile49 = "ok"
#If 1 Then
    If True Then
#End If
    End If
End Function
'== TCompile50
Option Explicit
Public Function Compile50() As String
    Compile50 = "ok"
#If 1.5 Then
#Else
    x =
#End If
End Function
'== TCompile51
Option Explicit
Public Function Compile51() As String
    Compile51 = "ok"
#If Not 1 Then
#Else
    x =
#End If
End Function
'== TCompile52
Option Explicit
Public Function Compile52() As String
    Compile52 = "ok"
#If Win64 = True Then
    x =
#End If
End Function
'== TCompile53
Option Explicit
Public Function Compile53() As String
    Compile53 = "ok"
#If TypeOf 5 Is 5 Then
#End If
End Function
'== TCompile54
Option Explicit
Public Function Compile54() As String
    Compile54 = "ok"
#End If
#If 1 Then
End Function
'== TLine1
Option Explicit
Public Function Line1() As String
    Line1 = "ok"
    Dim x: x = 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1
End Function
'== TLine2
Option Explicit
Public Function Line2() As String
    Line2 = "ok"
    Dim x: x = 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1
End Function
'== TLine3
Option Explicit
Public Function Line3() As String
    Line3 = "ok"
    Dim x: x = 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1 _
    + 1
End Function
'== TLine4
Option Explicit
Public Function Line4() As String
    Line4 = "ok"
    Dim aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa
End Function
'== TLine5
Option Explicit
Public Function Line5() As String
    Line5 = "ok"
    Dim aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa
End Function
'== TLine6
Option Explicit
Public Function Line6() As String
    Line6 = "ok"
    Dim x: x = "aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa"
End Function
'== TLine7
Option Explicit
Public Function Line7() As String
    Line7 = "ok"
    Dim x: x = ((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((1))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))
End Function
'== TLine8
Option Explicit
Public Function Line8() As String
    Line8 = "ok"
    Dim x: x = ((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((1))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))
End Function
