' Compiled one by one: every module is a program of its own, with those whose names begin with its name and "_".
' What does not compile answers with the words of Excel's message; what does, with "ok".
'== TMore1
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More1() As String
    More1 = "ok"
    If True Then Do While False: Loop
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore2
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More2() As String
    More2 = "ok"
    If True Then Do: Exit Do: Loop
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore3
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More3() As String
    More3 = "ok"
    If True Then While False: Wend
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore4
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More4() As String
    More4 = "ok"
    If True Then Select Case 1: Case 1: End Select
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore5
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More5() As String
    More5 = "ok"
    If True Then If False Then
    End If
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore6
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More6() As String
    More6 = "ok"
    If True Then If False Then
    End If
    End If
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore7
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More7() As String
    More7 = "ok"
    If False Then Beep: If True Then
    End If
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore8
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More8() As String
    More8 = "ok"
    10 If True Then
    End If
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore9
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More9() As String
    More9 = "ok"
    a: If True Then
    End If
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore10
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More10() As String
    More10 = "ok"
    If True Then If True Then Beep Else Beep
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore11
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More11() As String
    More11 = "ok"
    If True Then Beep: Beep Else Beep: Beep
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore12
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More12() As String
    More12 = "ok"
    If True Then Beep End If
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore13
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More13() As String
    More13 = "ok"
    If True Then Beep: End If
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore14
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More14() As String
    More14 = "ok"
    If True Then: Else: End If
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore15
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More15() As String
    More15 = "ok"
    If True Then
    Else: Beep
    End If
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore16
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More16() As String
    More16 = "ok"
    If True Then
    ElseIf True Then Beep
    End If
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore17
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More17() As String
    More17 = "ok"
    If True Then
    Beep: Else
    End If
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore18
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More18() As String
    More18 = "ok"
    If True Then
    Else Beep
    End If
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore19
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More19() As String
    More19 = "ok"
    Dim c As New Collection, v
    For Each v In (c)
    Next
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore20
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More20() As String
    More20 = "ok"
    Dim c As New Collection, v
    c.Add New Collection
    For Each v In c.Item(1)
    Next
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore21
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More21() As String
    More21 = "ok"
    Dim c As New Collection, v
    For Each v In Col1
    Next
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore22
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More22() As String
    More22 = "ok"
    Dim v
    For Each v In Arr1
    Next
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore23
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More23() As String
    More23 = "ok"
    Dim v
    For Each v In One
    Next
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore24
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More24() As String
    More24 = "ok"
    Dim v, a(2) As String * 3
    For Each v In a
    Next
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore25
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More25() As String
    More25 = "ok"
    Dim v, r As Rec
    For Each v In r
    Next
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore26
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More26() As String
    More26 = "ok"
    Dim v, a(2) As Collection
    For Each v In a
    Next
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore27
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More27() As String
    More27 = "ok"
    Dim v
    For Each v In "a"
    Next
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore28
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More28() As String
    More28 = "ok"
    Dim v
    For Each v In 1 + 1
    Next
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore29
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More29() As String
    More29 = "ok"
    Select Case 1
    a:
    Case 1
    End Select
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore30
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More30() As String
    More30 = "ok"
    Select Case 1
    Const q = 1
    Case 1
    End Select
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore31
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More31() As String
    More31 = "ok"
    Select Case 1
    Static q
    Case 1
    End Select
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore32
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More32() As String
    More32 = "ok"
    Select Case 1
    ' a
    Case 1
    End Select
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore33
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More33() As String
    More33 = "ok"
    Select Case 1
    10 Case 1
    End Select
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore34
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More34() As String
    More34 = "ok"
    Select Case 1: Case 1: End Select
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore35
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More35() As String
    More35 = "ok"
    Select Case 1 Case 1: End Select
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore36
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More36() As String
    More36 = "ok"
    Select Case 1
    Case 1: Beep
    Case 2: Beep: Case Else: Beep
    End Select
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore37
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More37() As String
    More37 = "ok"
    Select Case 1
#If 1 Then
    Case 1
#End If
    End Select
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore38
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More38() As String
    More38 = "ok"
    Select Case 1
    Rem a
    Case 1
    End Select
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore39
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More39() As String
    More39 = "ok"
    Dim r As Rec, x: x = r.a(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore40
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More40() As String
    More40 = "ok"
    Dim r As Rec, x: x = r.a.b
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore41
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More41() As String
    More41 = "ok"
    Dim x: x = One(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore42
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More42() As String
    More42 = "ok"
    Dim x: x = Vnt(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore43
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More43() As String
    More43 = "ok"
    Dim x: x = Obj1(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore44
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More44() As String
    More44 = "ok"
    Dim x: x = Col1(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore45
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More45() As String
    More45 = "ok"
    Dim x: x = Arr1(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore46
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More46() As String
    More46 = "ok"
    Dim x: x = Arr1()(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore47
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More47() As String
    More47 = "ok"
    One(1) = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore48
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More48() As String
    More48 = "ok"
    Vnt(1) = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore49
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More49() As String
    More49 = "ok"
    One = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore50
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More50() As String
    More50 = "ok"
    Vnt = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore51
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More51() As String
    More51 = "ok"
    Obj1 = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore52
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More52() As String
    More52 = "ok"
    Col1 = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore53
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More53() As String
    More53 = "ok"
    Arr1 = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore54
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More54() As String
    More54 = "ok"
    Set One = Nothing
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore55
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More55() As String
    More55 = "ok"
    Set Vnt = Nothing
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore56
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More56() As String
    More56 = "ok"
    Set Obj1 = Nothing
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore57
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More57() As String
    More57 = "ok"
    Set Col1 = Nothing
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore58
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More58() As String
    More58 = "ok"
    One.x = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore59
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More59() As String
    More59 = "ok"
    Vnt.x = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore60
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More60() As String
    More60 = "ok"
    Obj1.x = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore61
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More61() As String
    More61 = "ok"
    Col1.x = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore62
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More62() As String
    More62 = "ok"
    Dim x: x = Cst(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore63
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More63() As String
    More63 = "ok"
    Dim x: x = vbCr(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore64
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More64() As String
    More64 = "ok"
    Cst 1
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore65
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More65() As String
    More65 = "ok"
    Cst
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore66
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More66() As String
    More66 = "ok"
    vbCr
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore67
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More67() As String
    More67 = "ok"
    Dim x: x = "a"(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore68
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More68() As String
    More68 = "ok"
    Dim x: x = (5).x
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore69
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More69() As String
    More69 = "ok"
    Dim x: x = "a".x
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore70
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More70() As String
    More70 = "ok"
    Dim x: x = Now(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore71
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More71() As String
    More71 = "ok"
    Dim x: x = Now().x
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore72
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More72() As String
    More72 = "ok"
    Dim x: x = Now.x
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore73
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More73() As String
    More73 = "ok"
    Dim x: x = CInt(5).x
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore74
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More74() As String
    More74 = "ok"
    Dim x: x = Abs(5)(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore75
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More75() As String
    More75 = "ok"
    Dim x: x = Left("a", 1).x
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore76
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More76() As String
    More76 = "ok"
    Dim x: x = Left("a", 1)(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore77
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More77() As String
    More77 = "ok"
    Dim x: x = Array(1).x
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore78
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More78() As String
    More78 = "ok"
    Dim x: x = Err(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore79
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More79() As String
    More79 = "ok"
    Dim x: x = Err.Number(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore80
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More80() As String
    More80 = "ok"
    Dim x: x = Err.Number.y
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore81
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More81() As String
    More81 = "ok"
    Dim a(2), x: x = UBound((a))
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore82
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More82() As String
    More82 = "ok"
    Dim a(2), x: x = UBound(a())
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore83
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More83() As String
    More83 = "ok"
    Dim a(2), x: x = UBound(a, 1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore84
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More84() As String
    More84 = "ok"
    Dim a(2), x: x = UBound(a, 1, 1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore85
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More85() As String
    More85 = "ok"
    Dim a(2), x: x = UBound()
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore86
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More86() As String
    More86 = "ok"
    Dim a(2), x: x = UBound(Array:=a)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore87
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More87() As String
    More87 = "ok"
    Dim r As Rec, x: x = UBound(r.list)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore88
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More88() As String
    More88 = "ok"
    Dim x: x = UBound(One)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore89
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More89() As String
    More89 = "ok"
    Dim x: x = UBound(Arr1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore90
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More90() As String
    More90 = "ok"
    Dim x: x = UBound(Nothing)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore91
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More91() As String
    More91 = "ok"
    Dim c As New Collection, x: x = UBound(c)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore92
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More92() As String
    More92 = "ok"
    Dim x: x = VBA.UBound(Array(1))
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore93
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More93() As String
    More93 = "ok"
    Dim x: x = UBound(VBA.Array(1))
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore94
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More94() As String
    More94 = "ok"
    Dim r As Rec, x: x = UBound(r)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore95
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More95() As String
    More95 = "ok"
    Dim x: x = UBound(Nope)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore96
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More96() As String
    More96 = "ok"
    Dim Name As Object: Name.Delete
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore97
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More97() As String
    More97 = "ok"
    Dim Name: Name = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore98
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More98() As String
    More98 = "ok"
    Dim Name As Object: Name.x = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore99
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More99() As String
    More99 = "ok"
    Dim Line: Line = 1
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore100
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More100() As String
    More100 = "ok"
    Dim Line As Object: Line.x
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore101
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More101() As String
    More101 = "ok"
    Dim Width: Width = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore102
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More102() As String
    More102 = "ok"
    Mid = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore103
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More103() As String
    More103 = "ok"
    Dim Mid: Mid = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore104
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More104() As String
    More104 = "ok"
    Dim Error: Error = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore105
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More105() As String
    More105 = "ok"
    Dim Reset: Reset = 1
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore106
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More106() As String
    More106 = "ok"
    Dim Access: Access = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore107
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More107() As String
    More107 = "ok"
    Dim Name As Object: Set Name = Nothing
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore108
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More108() As String
    More108 = "ok"
    Dim x: Name x As x
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore109
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More109() As String
    More109 = "ok"
    Dim Object: Object = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore110
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More110() As String
    More110 = "ok"
    Dim Text: Text = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore111
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More111() As String
    More111 = "ok"
    Dim Step: Step = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore112
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More112() As String
    More112 = "ok"
    Dim Property: Property = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore113
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More113() As String
    More113 = "ok"
    Dim Binary: Binary = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore114
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More114() As String
    More114 = "ok"
    Dim Lib: Lib = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore115
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More115() As String
    More115 = "ok"
    Dim Alias: Alias = 1
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore116
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More116() As String
    More116 = "ok"
    Dim PtrSafe: PtrSafe = 1
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore117
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More117() As String
    More117 = "ok"
    Dim Abs
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore118
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More118() As String
    More118 = "ok"
    Dim Array
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore119
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More119() As String
    More119 = "ok"
    Dim CStr
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore120
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More120() As String
    More120 = "ok"
    Dim CDec
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore121
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More121() As String
    More121 = "ok"
    Dim CVErr
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore122
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More122() As String
    More122 = "ok"
    Dim InputB
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore123
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More123() As String
    More123 = "ok"
    Dim LBound
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore124
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More124() As String
    More124 = "ok"
    Dim LenB
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore125
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More125() As String
    More125 = "ok"
    Dim Len
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore126
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More126() As String
    More126 = "ok"
    Dim MidB
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore127
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More127() As String
    More127 = "ok"
    Dim Scale
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore128
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More128() As String
    More128 = "ok"
    Dim Circle
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore129
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More129() As String
    More129 = "ok"
    Dim PSet
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore130
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More130() As String
    More130 = "ok"
    Dim Print
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore131
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More131() As String
    More131 = "ok"
    Dim Write
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore132
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More132() As String
    More132 = "ok"
    Dim Tab
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore133
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More133() As String
    More133 = "ok"
    Dim Spc
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore134
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More134() As String
    More134 = "ok"
    Dim Shared
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore135
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More135() As String
    More135 = "ok"
    Dim Decimal
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore136
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More136() As String
    More136 = "ok"
    Dim Any
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore137
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More137() As String
    More137 = "ok"
    Dim Attribute
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore138
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More138() As String
    More138 = "ok"
    Dim CDecl
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore139
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More139() As String
    More139 = "ok"
    Dim Debug
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore140
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More140() As String
    More140 = "ok"
    Dim Global
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore141
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More141() As String
    More141 = "ok"
    Dim Event
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore142
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More142() As String
    More142 = "ok"
    Dim DoEvents
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore143
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More143() As String
    More143 = "ok"
    Dim Seek
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore144
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More144() As String
    More144 = "ok"
    Dim Lock
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore145
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More145() As String
    More145 = "ok"
    Dim Put
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore146
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More146() As String
    More146 = "ok"
    Dim Get
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore147
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More147() As String
    More147 = "ok"
    Dim Open
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore148
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More148() As String
    More148 = "ok"
    Dim Close
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore149
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More149() As String
    More149 = "ok"
    Dim Until
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore150
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More150() As String
    More150 = "ok"
    Dim Enum
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore151
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More151() As String
    More151 = "ok"
    Dim LongPtr
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore152
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More152() As String
    More152 = "ok"
    Dim LongLong
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore153
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More153() As String
    More153 = "ok"
    Dim CLngPtr
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore154
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More154() As String
    More154 = "ok"
    Dim EndIf
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore155
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More155() As String
    More155 = "ok"
    Dim Rem: x
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore156
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More156() As String
    More156 = "ok"
    Dim GoSub
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore157
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More157() As String
    More157 = "ok"
    Dim RSet
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore158
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More158() As String
    More158 = "ok"
    Dim Input
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore159
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More159() As String
    More159 = "ok"
    Dim Friend
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore160
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More160() As String
    More160 = "ok"
    Dim DefInt
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore161
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More161() As String
    More161 = "ok"
    Dim DefDec
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore162
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More162() As String
    More162 = "ok"
    Dim Fix
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore163
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More163() As String
    More163 = "ok"
    Dim Sgn
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore164
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More164() As String
    More164 = "ok"
    Dim Int
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore165
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More165() As String
    More165 = "ok"
    Dim Eqv
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore166
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More166() As String
    More166 = "ok"
    Dim r As New Collection: r.Print 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore167
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More167() As String
    More167 = "ok"
    Dim o As Object: o.Print 5; 6
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore168
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More168() As String
    More168 = "ok"
    Dim o As Object: o.Circle (1, 2), 3
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore169
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More169() As String
    More169 = "ok"
    Dim o As Object: o.Line (1, 2)-(3, 4), 5, B
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore170
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More170() As String
    More170 = "ok"
    Dim o As Object: o.PSet (1, 2), 3
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore171
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More171() As String
    More171 = "ok"
    Dim o As Object: o.Scale (1, 2)-(3, 4)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore172
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More172() As String
    More172 = "ok"
    Print 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore173
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More173() As String
    More173 = "ok"
    Print
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore174
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More174() As String
    More174 = "ok"
    ? 5; 6
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore175
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More175() As String
    More175 = "ok"
    Circle (1, 2), 3
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore176
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More176() As String
    More176 = "ok"
    PSet (1, 2), 3
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore177
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More177() As String
    More177 = "ok"
    Line (1, 2)-(3, 4)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore178
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More178() As String
    More178 = "ok"
    Scale (1, 2)-(3, 4)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore179
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More179() As String
    More179 = "ok"
    Dim c As New Collection, x: x = TypeOf (c) Is Collection
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore180
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More180() As String
    More180 = "ok"
    Dim x: x = TypeOf New Collection Is Collection
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore181
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More181() As String
    More181 = "ok"
    Dim c As New Collection, x: x = TypeOf c Is VBA.Collection
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore182
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More182() As String
    More182 = "ok"
    Dim c As New Collection, x: x = TypeOf c Is Rec
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore183
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More183() As String
    More183 = "ok"
    Dim c As New Collection, x: x = TypeOf c Is VbMsgBoxResult
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore184
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More184() As String
    More184 = "ok"
    Dim c As New Collection, x: x = TypeOf c Is TMore184
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore185
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More185() As String
    More185 = "ok"
    Dim c As New Collection, x: x = TypeOf c.Item(1) Is Collection
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore186
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More186() As String
    More186 = "ok"
    Dim c As New Collection, x: x = Not TypeOf c Is Collection
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore187
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More187() As String
    More187 = "ok"
    Dim c As New Collection, x: x = TypeOf c Is Collection = True
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore188
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More188() As String
    More188 = "ok"
    Dim x: Set x = New Rec
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore189
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More189() As String
    More189 = "ok"
    Dim x: Set x = New TMore189
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore190
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More190() As String
    More190 = "ok"
    Dim x: Set x = New VBA.Collection
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore191
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More191() As String
    More191 = "ok"
    Dim x: Set x = New Collection()
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore192
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More192() As String
    More192 = "ok"
    Dim x: Set x = New x
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore193
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More193() As String
    More193 = "ok"
    Dim x: Set x = (New Collection)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore194
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More194() As String
    More194 = "ok"
    Dim x: x = VarPtr(AddressOf One)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore195
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More195() As String
    More195 = "ok"
    Dim x: x = 1 + AddressOf One
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore196
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More196() As String
    More196 = "ok"
    Dim x: x = CLngPtr(AddressOf One)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore197
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More197() As String
    More197 = "ok"
    Vnt2 AddressOf One
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore198
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More198() As String
    More198 = "ok"
    Vnt2 (AddressOf One)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore199
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More199() As String
    More199 = "ok"
    Vnt2 a:=AddressOf One
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore200
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More200() As String
    More200 = "ok"
    Vnt2 AddressOf TMore200.One
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore201
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More201() As String
    More201 = "ok"
    Vnt2 AddressOf Collection
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore202
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More202() As String
    More202 = "ok"
    Vnt2 AddressOf Cst
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore203
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More203() As String
    More203 = "ok"
    Dim r As Rec: One2 r
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore204
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More204() As String
    More204 = "ok"
    Dim r As Rec: MsgBox r
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore205
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More205() As String
    More205 = "ok"
    Dim r As Rec, x: x = Left(r, 1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore206
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More206() As String
    More206 = "ok"
    Dim a(2): MsgBox a
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore207
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More207() As String
    More207 = "ok"
    Dim a(2), x: x = Left(a, 1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore208
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More208() As String
    More208 = "ok"
    Dim a(2), x: x = IsArray(a)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore209
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More209() As String
    More209 = "ok"
    Dim a(2) As Long: One2 a(1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore210
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More210() As String
    More210 = "ok"
    Dim r As Rec, x: x = VarType(r)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore211
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More211() As String
    More211 = "ok"
    Dim c As New Collection, x: x = VarType(c)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore212
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More212() As String
    More212 = "ok"
    Dim c As New Collection, x: x = Left(c, 1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore213
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More213() As String
    More213 = "ok"
    Dim x: x = Left(Nothing, 1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore214
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More214() As String
    More214 = "ok"
    Dim x: x = VarType(Nothing)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore215
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More215() As String
    More215 = "ok"
    Dim x: x = CStr(Nothing)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore216
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More216() As String
    More216 = "ok"
    Dim x: x = CStr(New Collection)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore217
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More217() As String
    More217 = "ok"
    Dim x: x = IsNull(Nothing)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore218
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More218() As String
    More218 = "ok"
    Dim c As New Collection: c.Add Nothing
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore219
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More219() As String
    More219 = "ok"
    Dim r As Rec, c As New Collection: c.Add r
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore220
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More220() As String
    More220 = "ok"
    Dim r As Rec: r.s = Nothing
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore221
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More221() As String
    More221 = "ok"
    Dim r As Rec, x: Set x = r
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore222
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More222() As String
    More222 = "ok"
    Dim r As Rec, x: x = r Is Nothing
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore223
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More223() As String
    More223 = "ok"
    Dim r As Rec, x: x = -r
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore224
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More224() As String
    More224 = "ok"
    Dim r As Rec, x: x = IIf(True, r, 1)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore225
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More225() As String
    More225 = "ok"
    Dim r As Rec, x: x = Array(r)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore226
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More226() As String
    More226 = "ok"
    Dim r As Rec, a(): a(1) = r
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore227
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More227() As String
    More227 = "ok"
    Dim r As Rec, x: x = r.a & r
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore228
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More228() As String
    More228 = "ok"
    Dim c As New Collection, s As String: s = c
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore229
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More229() As String
    More229 = "ok"
    Dim c As New Collection, x: x = c + 1
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore230
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More230() As String
    More230 = "ok"
    Dim c As New Collection: Do While c: Loop
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore231
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More231() As String
    More231 = "ok"
    Dim c As New Collection: If c Then
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore232
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More232() As String
    More232 = "ok"
    Dim c As New Collection, x: x = c And 1
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore233
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More233() As String
    More233 = "ok"
    Dim n As Long: n = Nothing
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore234
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More234() As String
    More234 = "ok"
    Dim c As New Collection, x: x = -c
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore235
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More235() As String
    More235 = "ok"
    Dim c As New Collection, x: x = Not c
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore236
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More236() As String
    More236 = "ok"
    Dim c As New Collection: Debug.Print c
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore237
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More237() As String
    More237 = "ok"
    Dim c As New Collection, a(2), x: x = a(c)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore238
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More238() As String
    More238 = "ok"
    Dim c As New Collection, i: For i = c To 2: Next
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore239
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More239() As String
    More239 = "ok"
    Dim c As New Collection: Select Case 1: Case c: End Select
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore240
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More240() As String
    More240 = "ok"
    Dim c As New Collection: On c GoTo a
    a:
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore241
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More241() As String
    More241 = "ok"
    Dim c As New Collection: Open c For Input As #1
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore242
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More242() As String
    More242 = "ok"
    Dim c As New Collection: Mid(c, 1) = "a"
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore243
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More243() As String
    More243 = "ok"
    Dim c As New Collection, s As String: Mid(s, c) = "a"
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore244
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More244() As String
    More244 = "ok"
    Dim a(2): Do While a: Loop
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore245
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More245() As String
    More245 = "ok"
    Dim a(2): On a GoTo a
    a:
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore246
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More246() As String
    More246 = "ok"
    Dim a(2), b(2), x: x = b(a)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore247
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More247() As String
    More247 = "ok"
    Dim o As Object: o = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore248
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More248() As String
    More248 = "ok"
    Dim o As Object, x: x = o + 1
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore249
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More249() As String
    More249 = "ok"
    Dim o As Object, n As Long: Lng2 o
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore250
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More250() As String
    More250 = "ok"
    Dim o As Object: ByV2 o
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore251
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More251() As String
    More251 = "ok"
    Const c = "a", d As Long = c
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore252
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More252() As String
    More252 = "ok"
    Const c = 5: c = 6
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore253
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More253() As String
    More253 = "ok"
    Const c = 5: Dim a(c)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore254
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More254() As String
    More254 = "ok"
    Const c = n: Dim n
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore255
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More255() As String
    More255 = "ok"
    Dim n: Const c = n
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore256
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More256() As String
    More256 = "ok"
    Const c = 5: Lng2 c
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore257
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More257() As String
    More257 = "ok"
    Const c As Integer = 40000
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore258
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More258() As String
    More258 = "ok"
    Const c = 1 / 0
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore259
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More259() As String
    More259 = "ok"
    Const c = Len("a")
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore260
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More260() As String
    More260 = "ok"
    Const c = Chr(5)
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore261
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More261() As String
    More261 = "ok"
    Const c
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore262
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More262() As String
    More262 = "ok"
    Const c = 5, c = 6
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore263
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More263() As String
    More263 = "ok"
    Const c = c
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore264
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More264() As String
    More264 = "ok"
    Const c As Nope = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore265
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More265() As String
    More265 = "ok"
    Const c As Collection = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore266
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More266() As String
    More266 = "ok"
    Const c = Nothing
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore267
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More267() As String
    More267 = "ok"
    Dim c: Const c = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore268
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More268() As String
    More268 = "ok"
    Static n As Long: n = 5
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore269
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More269() As String
    More269 = "ok"
    Static Function F(): End Function
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore270
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More270() As String
    More270 = "ok"
    Dim a(2 To Len("abc"))
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore271
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More271() As String
    More271 = "ok"
    Dim a(Abs(-3))
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore272
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More272() As String
    More272 = "ok"
    Dim a(Asc("a"))
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
'== TMore273
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function More273() As String
    More273 = "ok"
    Dim s As String * Len("abc")
End Function
Function One() As Long: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
Function Col1() As Collection: End Function
Function Arr1() As Long(): End Function
Sub One2(a As Rec): End Sub
Sub Vnt2(ByVal a): End Sub
Sub Lng2(a As Long): End Sub
Sub ByV2(ByVal a As Long): End Sub
