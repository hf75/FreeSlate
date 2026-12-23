' Compiled one by one: every module is a program of its own, with those whose names begin with its name and "_".
' What does not compile answers with the words of Excel's message; what does, with "ok".
'== TBlock1
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block1() As String
    Block1 = "ok"
    Dim i
    For i = 1 To 2
End Function
'== TBlock2
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block2() As String
    Block2 = "ok"
    Next
End Function
'== TBlock3
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block3() As String
    Block3 = "ok"
    Do
End Function
'== TBlock4
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block4() As String
    Block4 = "ok"
    Loop
End Function
'== TBlock5
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block5() As String
    Block5 = "ok"
    While True
End Function
'== TBlock6
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block6() As String
    Block6 = "ok"
    Wend
End Function
'== TBlock7
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block7() As String
    Block7 = "ok"
    If True Then
End Function
'== TBlock8
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block8() As String
    Block8 = "ok"
    End If
End Function
'== TBlock9
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block9() As String
    Block9 = "ok"
    Else
End Function
'== TBlock10
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block10() As String
    Block10 = "ok"
    ElseIf True Then
End Function
'== TBlock11
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block11() As String
    Block11 = "ok"
    Select Case 1
End Function
'== TBlock12
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block12() As String
    Block12 = "ok"
    End Select
End Function
'== TBlock13
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block13() As String
    Block13 = "ok"
    Case 1
End Function
'== TBlock14
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block14() As String
    Block14 = "ok"
    Case Else
End Function
'== TBlock15
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block15() As String
    Block15 = "ok"
    With New Collection
End Function
'== TBlock16
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block16() As String
    Block16 = "ok"
    End With
End Function
'== TBlock17
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block17() As String
    Block17 = "ok"
    Dim i
    For i = 1 To 2
    If True Then
    Next
    End If
End Function
'== TBlock18
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block18() As String
    Block18 = "ok"
    Dim i
    For i = 1 To 2
    Do
    Next
    Loop
End Function
'== TBlock19
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block19() As String
    Block19 = "ok"
    Dim i
    If True Then For i = 1 To 2: Next
End Function
'== TBlock20
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block20() As String
    Block20 = "ok"
    If True Then With New Collection: End With
End Function
'== TBlock21
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block21() As String
    Block21 = "ok"
    Dim i, j
    For i = 1 To 2
    Next j
End Function
'== TBlock22
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block22() As String
    Block22 = "ok"
    Dim i
    For i = 1 To 2
    For i = 1 To 2
    Next
    Next
End Function
'== TBlock23
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block23() As String
    Block23 = "ok"
    Dim i, j
    For i = 1 To 2
    For j = 1 To 2
    Next j, i
End Function
'== TBlock24
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block24() As String
    Block24 = "ok"
    Dim i, j
    For i = 1 To 2
    For j = 1 To 2
    Next i, j
End Function
'== TBlock25
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block25() As String
    Block25 = "ok"
    Dim i
    For i = 1 To 2
    Next i, i
End Function
'== TBlock26
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block26() As String
    Block26 = "ok"
    Dim s As String
    For s = 1 To 2
    Next
End Function
'== TBlock27
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block27() As String
    Block27 = "ok"
    Dim b As Boolean
    For b = 0 To 1
    Next
End Function
'== TBlock28
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block28() As String
    Block28 = "ok"
    Dim d As Date
    For d = 1 To 2
    Next
End Function
'== TBlock29
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block29() As String
    Block29 = "ok"
    Dim c As Currency
    For c = 1 To 2
    Next
End Function
'== TBlock30
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block30() As String
    Block30 = "ok"
    Dim a(3)
    For a(1) = 1 To 2
    Next
End Function
'== TBlock31
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block31() As String
    Block31 = "ok"
    Dim r As Rec
    For r.a = 1 To 2
    Next
End Function
'== TBlock32
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block32() As String
    Block32 = "ok"
    Dim r As Rec
    For r = 1 To 2
    Next
End Function
'== TBlock33
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block33() As String
    Block33 = "ok"
    Do While True
    Loop While True
End Function
'== TBlock34
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block34() As String
    Block34 = "ok"
    Do Until True
    Loop Until True
End Function
'== TBlock35
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block35() As String
    Block35 = "ok"
    If True Then
    Else
    Else
    End If
End Function
'== TBlock36
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block36() As String
    Block36 = "ok"
    If True Then
    Else
    ElseIf True Then
    End If
End Function
'== TBlock37
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block37() As String
    Block37 = "ok"
    Select Case 1
    Dim x
    Case 1
    End Select
End Function
'== TBlock38
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block38() As String
    Block38 = "ok"
    Select Case 1
    x = 1
    Case 1
    End Select
End Function
'== TBlock39
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block39() As String
    Block39 = "ok"
    Select Case 1
    Case Else
    Case 1
    End Select
End Function
'== TBlock40
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block40() As String
    Block40 = "ok"
    Select Case 1
    Case Else
    Case Else
    End Select
End Function
'== TBlock41
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block41() As String
    Block41 = "ok"
    Exit For
End Function
'== TBlock42
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block42() As String
    Block42 = "ok"
    Exit Do
End Function
'== TBlock43
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block43() As String
    Block43 = "ok"
    Exit Sub
End Function
'== TBlock44
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block44() As String
    Block44 = "ok"
    Exit Property
End Function
'== TBlock45
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block45() As String
    Block45 = "ok"
    Exit While
End Function
'== TBlock46
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block46() As String
    Block46 = "ok"
    Exit
End Function
'== TBlock47
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block47() As String
    Block47 = "ok"
    Dim n As Long, a(3)
    For Each n In a
    Next
End Function
'== TBlock48
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block48() As String
    Block48 = "ok"
    Dim v, n As Long
    For Each v In n
    Next
End Function
'== TBlock49
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block49() As String
    Block49 = "ok"
    Dim v, s As String
    For Each v In s
    Next
End Function
'== TBlock50
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block50() As String
    Block50 = "ok"
    Dim c As Collection, a(3) As Object
    For Each c In a
    Next
End Function
'== TBlock51
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block51() As String
    Block51 = "ok"
    Dim v, a(3) As Rec
    For Each v In a
    Next
End Function
'== TBlock52
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block52() As String
    Block52 = "ok"
    GoTo Nope
End Function
'== TBlock53
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block53() As String
    Block53 = "ok"
    a:
    a:
End Function
'== TBlock54
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block54() As String
    Block54 = "ok"
    1
    1
End Function
'== TBlock55
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block55() As String
    Block55 = "ok"
    GoTo 5
End Function
'== TBlock56
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block56() As String
    Block56 = "ok"
    GoSub Nope
End Function
'== TBlock57
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block57() As String
    Block57 = "ok"
    On Error GoTo Nope
End Function
'== TBlock58
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block58() As String
    Block58 = "ok"
    Resume Nope
End Function
'== TBlock59
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block59() As String
    Block59 = "ok"
    On 1 GoTo Nope
End Function
'== TBlock60
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block60() As String
    Block60 = "ok"
    a:
    GoTo a
    b: GoTo b
End Function
'== TBlock61
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block61() As String
    Block61 = "ok"
    Dim v
    For Each v In New Collection
    Next
End Function
'== TBlock62
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block62() As String
    Block62 = "ok"
    If True Then
    End If End If
End Function
'== TBlock63
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block63() As String
    Block63 = "ok"
    If True Then: End If
End Function
'== TBlock64
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block64() As String
    Block64 = "ok"
    If True Then
    Else If False Then
    End If
End Function
'== TBlock65
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block65() As String
    Block65 = "ok"
    If True
    End If
End Function
'== TBlock66
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block66() As String
    Block66 = "ok"
    If True Then Else
End Function
'== TBlock67
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block67() As String
    Block67 = "ok"
    If True Then
End Function
'== TBlock68
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block68() As String
    Block68 = "ok"
    Do
    Wend
End Function
'== TBlock69
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block69() As String
    Block69 = "ok"
    While True
    Loop
End Function
'== TBlock70
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block70() As String
    Block70 = "ok"
    While True
    Exit While
    Wend
End Function
'== TBlock71
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block71() As String
    Block71 = "ok"
    Dim v, c As New Collection
    For Each v In c
    Next w
End Function
'== TBlock72
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block72() As String
    Block72 = "ok"
    Dim v, c As New Collection
    For Each v In c
    Next v
End Function
'== TBlock73
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block73() As String
    Block73 = "ok"
    Dim v, c As New Collection
    For Each v In c
    For Each v In c
    Next
    Next
End Function
'== TBlock74
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block74() As String
    Block74 = "ok"
    Dim i
    For i = 1 To 2 Step
    Next
End Function
'== TBlock75
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block75() As String
    Block75 = "ok"
    Dim i
    For i = 1
    Next
End Function
'== TBlock76
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block76() As String
    Block76 = "ok"
    Dim i
    For i 1 To 2
    Next
End Function
'== TBlock77
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block77() As String
    Block77 = "ok"
    Dim i
    For Each i
    Next
End Function
'== TBlock78
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block78() As String
    Block78 = "ok"
    Dim v
    For Each v In
    Next
End Function
'== TBlock79
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block79() As String
    Block79 = "ok"
    Dim v
    For Each v In 5
    Next
End Function
'== TBlock80
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block80() As String
    Block80 = "ok"
    Dim v
    For Each v In Array(1)
    Next
End Function
'== TBlock81
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block81() As String
    Block81 = "ok"
    Dim v
    For Each v In v
    Next
End Function
'== TBlock82
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block82() As String
    Block82 = "ok"
    Dim v
    For Each v In Nothing
    Next
End Function
'== TBlock83
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block83() As String
    Block83 = "ok"
    Dim v As Variant, r As Rec
    For Each v In r.list
    Next
End Function
'== TBlock84
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block84() As String
    Block84 = "ok"
    Dim r As Rec, a(2) As Rec
    For Each r In a
    Next
End Function
'== TBlock85
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block85() As String
    Block85 = "ok"
    Dim o As Object, c As New Collection
    For Each o In c
    Next
End Function
'== TBlock86
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block86() As String
    Block86 = "ok"
    Dim c As Collection, d As New Collection
    For Each c In d
    Next
End Function
'== TBlock87
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block87() As String
    Block87 = "ok"
    Dim v(2), c As New Collection
    For Each v(1) In c
    Next
End Function
'== TBlock88
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block88() As String
    Block88 = "ok"
    Select Case 1
    Case
    End Select
End Function
'== TBlock89
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block89() As String
    Block89 = "ok"
    Select Case
    End Select
End Function
'== TBlock90
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block90() As String
    Block90 = "ok"
    Select 1
    End Select
End Function
'== TBlock91
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block91() As String
    Block91 = "ok"
    Select Case 1
    End Select
End Function
'== TBlock92
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block92() As String
    Block92 = "ok"
    Select Case 1
    Case Is 5
    End Select
End Function
'== TBlock93
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block93() As String
    Block93 = "ok"
    Select Case 1
    Case Is = 5, 1 To 3, > 4
    End Select
End Function
'== TBlock94
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block94() As String
    Block94 = "ok"
    Select Case 1
    Case 1 To
    End Select
End Function
'== TBlock95
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block95() As String
    Block95 = "ok"
    Select Case New Collection
    Case 1
    End Select
End Function
'== TBlock96
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block96() As String
    Block96 = "ok"
    Select Case Nothing
    Case 1
    End Select
End Function
'== TBlock97
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block97() As String
    Block97 = "ok"
    Dim r As Rec
    Select Case r
    Case 1
    End Select
End Function
'== TBlock98
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block98() As String
    Block98 = "ok"
    Select Case 1
    Case "a"
    End Select
End Function
'== TBlock99
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block99() As String
    Block99 = "ok"
    Do While
    Loop
End Function
'== TBlock100
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block100() As String
    Block100 = "ok"
    Do True
    Loop
End Function
'== TBlock101
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block101() As String
    Block101 = "ok"
    Loop Until True
End Function
'== TBlock102
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block102() As String
    Block102 = "ok"
    With
    End With
End Function
'== TBlock103
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block103() As String
    Block103 = "ok"
    If Then
    End If
End Function
'== TBlock104
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block104() As String
    Block104 = "ok"
    10 Dim x
    10 Dim y
End Function
'== TBlock105
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block105() As String
    Block105 = "ok"
    a: b: c: a: d:
End Function
'== TBlock106
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block106() As String
    Block106 = "ok"
    Dim a
    a: a = 1
End Function
'== TBlock107
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block107() As String
    Block107 = "ok"
    Dim n As Long
    GoTo n
    n:
End Function
'== TBlock108
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block108() As String
    Block108 = "ok"
    ElseIf True Then
    End If
End Function
'== TBlock109
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block109() As String
    Block109 = "ok"
    If True Then
    ElseIf True
    End If
End Function
'== TBlock110
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block110() As String
    Block110 = "ok"
    If "a" Then
    End If
End Function
'== TBlock111
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block111() As String
    Block111 = "ok"
    If Nothing Then
    End If
End Function
'== TBlock112
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block112() As String
    Block112 = "ok"
    If New Collection Then
    End If
End Function
'== TBlock113
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block113() As String
    Block113 = "ok"
    Dim n As Long
    If n Then n = 1 Else n = 2: n = 3
End Function
'== TBlock114
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block114() As String
    Block114 = "ok"
    If True Then If False Then Else Else
End Function
'== TBlock115
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block115() As String
    Block115 = "ok"
    If True Then Do
End Function
'== TBlock116
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block116() As String
    Block116 = "ok"
    If True Then Loop
End Function
'== TBlock117
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block117() As String
    Block117 = "ok"
    Dim i
    For i = 1 To 2: If i = 1 Then Next
End Function
'== TBlock118
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block118() As String
    Block118 = "ok"
    On Error GoTo 1
    1
End Function
'== TBlock119
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block119() As String
    Block119 = "ok"
    On Error
End Function
'== TBlock120
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block120() As String
    Block120 = "ok"
    On Error Resume
End Function
'== TBlock121
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block121() As String
    Block121 = "ok"
    On Error GoTo
End Function
'== TBlock122
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block122() As String
    Block122 = "ok"
    On Error GoTo 0
End Function
'== TBlock123
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block123() As String
    Block123 = "ok"
    On Error GoTo -1
End Function
'== TBlock124
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block124() As String
    Block124 = "ok"
    On Error GoTo -2
End Function
'== TBlock125
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block125() As String
    Block125 = "ok"
    Resume 0
End Function
'== TBlock126
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block126() As String
    Block126 = "ok"
    Resume Next
End Function
'== TBlock127
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block127() As String
    Block127 = "ok"
    Resume Next 5
End Function
'== TBlock128
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block128() As String
    Block128 = "ok"
    Static x: Static x
End Function
'== TBlock129
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block129() As String
    Block129 = "ok"
    Stop 5
End Function
'== TBlock130
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block130() As String
    Block130 = "ok"
    End 5
End Function
'== TBlock131
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block131() As String
    Block131 = "ok"
    Return 5
End Function
'== TBlock132
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block132() As String
    Block132 = "ok"
    Return
End Function
'== TBlock133
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Block133() As String
    Block133 = "ok"
    GoSub a: Exit Function
    a: Return
End Function
'== TEnd1
Option Explicit
Public Function End1() As String
    End1 = "ok"
End Function
Sub A()
'== TEnd2
Option Explicit
Public Function End2() As String
    End2 = "ok"
End Function
Sub A(): End Function
'== TEnd3
Option Explicit
Public Function End3() As String
    End3 = "ok"
End Function
Function A()
End Sub
'== TEnd4
Option Explicit
Public Function End4() As String
    End4 = "ok"
End Function
Sub A()
Sub B()
End Sub
End Sub
'== TEnd5
Option Explicit
Public Function End5() As String
    End5 = "ok"
End Function
End Sub
'== TEnd6
Option Explicit
Public Function End6() As String
    End6 = "ok"
End Function
Property Get P()
End Sub
'== TEnd7
Option Explicit
Public Function End7() As String
    End7 = "ok"
End Function
Sub A()
Exit Function
End Sub
'== TEnd8
Option Explicit
Public Function End8() As String
    End8 = "ok"
End Function
Property Get P()
Exit Function
End Property
'== TEnd9
Option Explicit
Public Function End9() As String
    End9 = "ok"
End Function
Sub A()
Exit Property
End Sub
'== TEnd10
Option Explicit
Public Function End10() As String
    End10 = "ok"
End Function
Sub A(): End Sub: Sub B(): End Sub
'== TEnd11
Option Explicit
Public Function End11() As String
    End11 = "ok"
End Function
x = 1
'== TEnd12
Option Explicit
Public Function End12() As String
    End12 = "ok"
End Function
Dim x
'== TEnd13
Option Explicit
Public Function End13() As String
    End13 = "ok"
End Function
Const x = 1
'== TEnd14
Option Explicit
Public Function End14() As String
    End14 = "ok"
End Function
Option Base 1
'== TEnd15
Option Explicit
Public Function End15() As String
    End15 = "ok"
End Function
' comment
Rem comment
'== TEnd16
Option Explicit
Public Function End16() As String
    End16 = "ok"
End Function
Sub A()
End Sub x
'== TEnd17
Option Explicit
Public Function End17() As String
    End17 = "ok"
End Function
Sub A() x = 1
End Sub
'== TEnd18
Option Explicit
Public Function End18() As String
    End18 = "ok"
End Function
Function A() As Long()
End Function
'== TEnd19
Option Explicit
Public Function End19() As String
    End19 = "ok"
End Function
Sub A() As Long
End Sub
'== TEnd20
Option Explicit
Public Function End20() As String
    End20 = "ok"
End Function
Function A() As Nope
End Function
'== TEnd21
Option Explicit
Public Function End21() As String
    End21 = "ok"
End Function
Sub A()
x = 
End Sub
'== TEnd22
Option Explicit
Public Function End22() As String
    End22 = "ok"
End Function
Sub A()
x = 1
End Sub
'== TEnd23
Option Explicit
Public Function End23() As String
    End23 = "ok"
End Function
Sub A()
For
End Sub
'== TEnd24
Option Explicit
Public Function End24() As String
    End24 = "ok"
End Function
Sub A()
Dim i
For i = 1 To 2
End Sub
'== TEnd25
Option Explicit
Public Function End25() As String
    End25 = "ok"
End Function
Sub A()
Dim i As Long: Set i = Nothing
End Sub
'== TEnd26
Option Explicit
Public Function End26() As String
    End26 = "ok"
End Function
Sub A()
Nope
End Sub
'== TEnd27
Option Explicit
Public Function End27() As String
    End27 = "ok"
End Function
Sub A()
GoTo Nope
End Sub
'== TEnd28
Option Explicit
Public Function End28() As String
    End28 = "ok"
End Function
Sub A()
Dim x As Nope
End Sub
'== TEnd29
Option Explicit
Public Function End29() As String
    End29 = "ok"
End Function
Sub A(x As Nope)
End Sub
'== TEnd30
Option Explicit
Public Function End30() As String
    End30 = "ok"
End Function
#If 1 Then
Sub A(): End Sub
'== TEnd31
Option Explicit
Public Function End31() As String
    End31 = "ok"
End Function
Sub A()
Else
End Sub
'== TEnd32
Option Explicit
Public Function End32() As String
    End32 = "ok"
End Function
Sub A()
Dim a(-1 To -5)
End Sub
'== TEnd33
Option Explicit
Public Function End33() As String
    End33 = "ok"
End Function
Sub A()
If 1 Then
End Sub
'== TEnd34
Option Explicit
Public Function End34() As String
    End34 = "ok"
End Function
Sub A()
a b c = 
End Sub
'== TEnd35
Option Explicit
Public Function End35() As String
    End35 = "ok"
End Function
§
'== TEnd36
Option Explicit
Public Function End36() As String
    End36 = "ok"
End Function
Sub A()
"abc
End Sub
