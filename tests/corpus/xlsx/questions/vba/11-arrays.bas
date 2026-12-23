' Compiled one by one: every module is a program of its own, with those whose names begin with its name and "_".
' What does not compile answers with the words of Excel's message; what does, with "ok".
'== TArray1
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array1() As String
    Array1 = "ok"
    Dim a(3): ReDim a(5)
End Function
'== TArray2
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array2() As String
    Array2 = "ok"
    Dim a As Long: ReDim a(5)
End Function
'== TArray3
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array3() As String
    Array3 = "ok"
    Dim a: ReDim a(5)
End Function
'== TArray4
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array4() As String
    Array4 = "ok"
    Dim a() As Long: ReDim a(5) As Integer
End Function
'== TArray5
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array5() As String
    Array5 = "ok"
    Dim a() As Long: ReDim a(5) As Long
End Function
'== TArray6
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array6() As String
    Array6 = "ok"
    Dim x As Long: Erase x
End Function
'== TArray7
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array7() As String
    Array7 = "ok"
    Dim x: Erase x
End Function
'== TArray8
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array8() As String
    Array8 = "ok"
    Dim a(3), b(3): a = b
End Function
'== TArray9
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array9() As String
    Array9 = "ok"
    Dim a() As Long, b() As Integer: a = b
End Function
'== TArray10
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array10() As String
    Array10 = "ok"
    Dim a() As Long, b(3) As Long: a = b
End Function
'== TArray11
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array11() As String
    Array11 = "ok"
    Dim a(3) As Long, b() As Long: a = b
End Function
'== TArray12
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array12() As String
    Array12 = "ok"
    Dim a(3), x: x = a(1, 2)
End Function
'== TArray13
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array13() As String
    Array13 = "ok"
    Dim a(2, 2), x: x = a(1)
End Function
'== TArray14
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array14() As String
    Array14 = "ok"
    Dim a(), x: x = a(1, 2, 3)
End Function
'== TArray15
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array15() As String
    Array15 = "ok"
    Dim n As Long: Dim a(n)
End Function
'== TArray16
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array16() As String
    Array16 = "ok"
    Dim a(-1)
End Function
'== TArray17
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array17() As String
    Array17 = "ok"
    Dim a(3 To 1)
End Function
'== TArray18
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array18() As String
    Array18 = "ok"
    Dim a(-5)
End Function
'== TArray19
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array19() As String
    Array19 = "ok"
    Dim a(-3 To -1)
End Function
'== TArray20
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array20() As String
    Array20 = "ok"
    Dim a(100000000) As Long
End Function
'== TArray21
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array21() As String
    Array21 = "ok"
    Dim a(1000000000) As Double
End Function
'== TArray22
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array22() As String
    Array22 = "ok"
    Dim n As Long, x: x = n(1)
End Function
'== TArray23
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array23() As String
    Array23 = "ok"
    Dim n As Long: n(1) = 2
End Function
'== TArray24
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array24() As String
    Array24 = "ok"
    Dim a(3), x: x = a + 1
End Function
'== TArray25
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array25() As String
    Array25 = "ok"
    Dim a(3), b(3), x: x = a = b
End Function
'== TArray26
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array26() As String
    Array26 = "ok"
    Dim a(3), x: x = a & ""
End Function
'== TArray27
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array27() As String
    Array27 = "ok"
    Dim n As Long, x: x = UBound(n)
End Function
'== TArray28
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array28() As String
    Array28 = "ok"
    Dim v, x: x = UBound(v)
End Function
'== TArray29
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array29() As String
    Array29 = "ok"
    Dim b() As Byte: b = "abc"
End Function
'== TArray30
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array30() As String
    Array30 = "ok"
    Dim b() As Byte, x: b = "abc": x = b & "a"
End Function
'== TArray31
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array31() As String
    Array31 = "ok"
    Dim b() As Byte, s As String: b = "abc": s = b
End Function
'== TArray32
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array32() As String
    Array32 = "ok"
    Dim a(1) As Long, a(2) As Long
End Function
'== TArray33
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array33() As String
    Array33 = "ok"
    x = 1: Dim x
End Function
'== TArray34
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array34() As String
    Array34 = "ok"
    ReDim x(1)
End Function
'== TArray35
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array35() As String
    Array35 = "ok"
    ReDim x(1): x(1) = 5
End Function
'== TArray36
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array36() As String
    Array36 = "ok"
    Dim a(): ReDim a(1)(5)
End Function
'== TArray37
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array37() As String
    Array37 = "ok"
    Dim a(1 To 2, 3)
End Function
'== TArray38
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array38() As String
    Array38 = "ok"
    Dim a(1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1,1) As Byte
End Function
'== TArray39
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array39() As String
    Array39 = "ok"
    Dim a(1.5)
End Function
'== TArray40
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array40() As String
    Array40 = "ok"
    Dim a("2")
End Function
'== TArray41
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array41() As String
    Array41 = "ok"
    Dim a() As Long: a = Array(1)
End Function
'== TArray42
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array42() As String
    Array42 = "ok"
    Dim a() As Variant: a = Array(1)
End Function
'== TArray43
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array43() As String
    Array43 = "ok"
    Dim a(): a = Array(1)
End Function
'== TArray44
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array44() As String
    Array44 = "ok"
    Dim a(2): a = Array(1)
End Function
'== TArray45
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array45() As String
    Array45 = "ok"
    Dim a() As Long, n As Long: a = n
End Function
'== TArray46
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array46() As String
    Array46 = "ok"
    Dim a() As Long, v: a = v
End Function
'== TArray47
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array47() As String
    Array47 = "ok"
    Dim a(2) As Long, n As Long: n = a
End Function
'== TArray48
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array48() As String
    Array48 = "ok"
    Dim a(2) As Long, v: v = a
End Function
'== TArray49
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array49() As String
    Array49 = "ok"
    Dim a(2) As New Collection
End Function
'== TArray50
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array50() As String
    Array50 = "ok"
    Dim a(2) As Long, v: v = a()
End Function
'== TArray51
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array51() As String
    Array51 = "ok"
    Dim a() As Long: a() = a
End Function
'== TArray52
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array52() As String
    Array52 = "ok"
    Dim a() As Long: a(1) = 5
End Function
'== TArray53
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array53() As String
    Array53 = "ok"
    Dim a() As Long: Erase a()
End Function
'== TArray54
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array54() As String
    Array54 = "ok"
    Dim a() As Long: Erase a(1)
End Function
'== TArray55
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array55() As String
    Array55 = "ok"
    Erase
End Function
'== TArray56
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array56() As String
    Array56 = "ok"
    ReDim
End Function
'== TArray57
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array57() As String
    Array57 = "ok"
    ReDim a
End Function
'== TArray58
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array58() As String
    Array58 = "ok"
    Dim a(): ReDim a()
End Function
'== TArray59
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array59() As String
    Array59 = "ok"
    Dim a(): ReDim Preserve a(5)
End Function
'== TArray60
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array60() As String
    Array60 = "ok"
    Dim a(): ReDim a(5), a(6)
End Function
'== TArray61
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array61() As String
    Array61 = "ok"
    Dim a(1 To)
End Function
'== TArray62
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array62() As String
    Array62 = "ok"
    Dim a(To 5)
End Function
'== TArray63
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array63() As String
    Array63 = "ok"
    Dim a(1 To 2 To 3)
End Function
'== TArray64
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array64() As String
    Array64 = "ok"
    Dim a(5) As Long, x: x = a.b
End Function
'== TArray65
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array65() As String
    Array65 = "ok"
    Dim a(5) As Rec: a(1).a = 5
End Function
'== TArray66
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array66() As String
    Array66 = "ok"
    Dim a(5) As Rec: a.a = 5
End Function
'== TArray67
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array67() As String
    Array67 = "ok"
    Dim r As Rec: ReDim r.list(3)
End Function
'== TArray68
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array68() As String
    Array68 = "ok"
    Dim r As Rec: r.list(5) = 1
End Function
'== TArray69
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array69() As String
    Array69 = "ok"
    Dim r As Rec, x: x = r.list(1, 2)
End Function
'== TArray70
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array70() As String
    Array70 = "ok"
    Dim a(5), x: x = LBound(a, 2)
End Function
'== TArray71
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array71() As String
    Array71 = "ok"
    Dim a(5), x: x = LBound(a, 0)
End Function
'== TArray72
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array72() As String
    Array72 = "ok"
    Dim a(5), x: x = UBound(a(1))
End Function
'== TArray73
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array73() As String
    Array73 = "ok"
    Dim x: x = UBound(Array(1))
End Function
'== TArray74
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array74() As String
    Array74 = "ok"
    Dim x: x = UBound(5)
End Function
'== TArray75
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array75() As String
    Array75 = "ok"
    Dim s As String * 5, x: x = UBound(s)
End Function
'== TArray76
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array76() As String
    Array76 = "ok"
    Dim a(5), x: Set x = a
End Function
'== TArray77
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array77() As String
    Array77 = "ok"
    Dim a(5): Set a(1) = Nothing
End Function
'== TArray78
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array78() As String
    Array78 = "ok"
    Dim a(5) As Long: Set a(1) = Nothing
End Function
'== TArray79
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array79() As String
    Array79 = "ok"
    Dim a(vbYes)
End Function
'== TArray80
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array80() As String
    Array80 = "ok"
    Dim a(Len("ab"))
End Function
'== TArray81
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array81() As String
    Array81 = "ok"
    Dim a(5), x: x = a
End Function
'== TArray82
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array82() As String
    Array82 = "ok"
    Dim a(5), x: x = -a
End Function
'== TArray83
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array83() As String
    Array83 = "ok"
    Dim a(5), x: x = Not a
End Function
'== TArray84
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array84() As String
    Array84 = "ok"
    Dim a(5): If a Then
End Function
'== TArray85
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array85() As String
    Array85 = "ok"
    Dim a(5): Debug.Print a
End Function
'== TArray86
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array86() As String
    Array86 = "ok"
    Dim a(5) As String * 3: a(1) = "abcd"
End Function
'== TArray87
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array87() As String
    Array87 = "ok"
    Dim a() As String * 3: ReDim a(3)
End Function
'== TArray88
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array88() As String
    Array88 = "ok"
    Dim x(5) As Integer, y As Long: y = x("1")
End Function
'== TArray89
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array89() As String
    Array89 = "ok"
    Dim x(5) As Integer, y As Long: y = x(Nothing)
End Function
'== TArray90
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array90() As String
    Array90 = "ok"
    Static a(5): Static b()
End Function
'== TArray91
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array91() As String
    Array91 = "ok"
    Dim a(5) As VBA.Collection
End Function
'== TArray92
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array92() As String
    Array92 = "ok"
    Array() = 5
End Function
'== TArray93
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array93() As String
    Array93 = "ok"
    Dim x: x = Array
End Function
'== TArray94
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array94() As String
    Array94 = "ok"
    Dim v: v = Array(1)(0)
End Function
'== TArray95
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array95() As String
    Array95 = "ok"
    Dim v: v(1) = 5
End Function
'== TArray96
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array96() As String
    Array96 = "ok"
    Dim v: v()
End Function
'== TArray97
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array97() As String
    Array97 = "ok"
    Dim a(5): a(1)
End Function
'== TArray98
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array98() As String
    Array98 = "ok"
    Dim a(5): a
End Function
'== TArray99
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Array99() As String
    Array99 = "ok"
    Dim a(5): Call a(1)
End Function
