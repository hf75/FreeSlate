' Compiled one by one: every module is a program of its own, with those whose names begin with its name and "_".
' What does not compile answers with the words of Excel's message; what does, with "ok".
'== TFile1
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File1() As String
    File1 = "ok"
    Dim c As New Collection: Put #1, , c
End Function
'== TFile2
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File2() As String
    File2 = "ok"
    Dim c As New Collection: Get #1, , c
End Function
'== TFile3
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File3() As String
    File3 = "ok"
    Open "x" As #1
End Function
'== TFile4
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File4() As String
    File4 = "ok"
    Open "x" For Nope As #1
End Function
'== TFile5
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File5() As String
    File5 = "ok"
    Open "x" For Input
End Function
'== TFile6
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File6() As String
    File6 = "ok"
    Open For Input As #1
End Function
'== TFile7
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File7() As String
    File7 = "ok"
    Open "x" For Input As
End Function
'== TFile8
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File8() As String
    File8 = "ok"
    Close 1 2
End Function
'== TFile9
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File9() As String
    File9 = "ok"
    Close #1, 2, #3
End Function
'== TFile10
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File10() As String
    File10 = "ok"
    Line Input 1, s
End Function
'== TFile11
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File11() As String
    File11 = "ok"
    Dim s: Line Input #1
End Function
'== TFile12
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File12() As String
    File12 = "ok"
    Dim s: Line Input #1, s, s
End Function
'== TFile13
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File13() As String
    File13 = "ok"
    Dim a: Input #1
End Function
'== TFile14
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File14() As String
    File14 = "ok"
    Input 1, a
End Function
'== TFile15
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File15() As String
    File15 = "ok"
    Name "a"
End Function
'== TFile16
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File16() As String
    File16 = "ok"
    Name "a" As
End Function
'== TFile17
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File17() As String
    File17 = "ok"
    Print #1 "a"
End Function
'== TFile18
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File18() As String
    File18 = "ok"
    Print #1
End Function
'== TFile19
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File19() As String
    File19 = "ok"
    Print 1, "a"
End Function
'== TFile20
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File20() As String
    File20 = "ok"
    Write "a"
End Function
'== TFile21
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File21() As String
    File21 = "ok"
    Get 1, , 5
End Function
'== TFile22
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File22() As String
    File22 = "ok"
    Get #1, 5
End Function
'== TFile23
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File23() As String
    File23 = "ok"
    Get #1
End Function
'== TFile24
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File24() As String
    File24 = "ok"
    Put #1, , 5 + 5
End Function
'== TFile25
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File25() As String
    File25 = "ok"
    Seek #1
End Function
'== TFile26
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File26() As String
    File26 = "ok"
    Seek 1, 5
End Function
'== TFile27
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File27() As String
    File27 = "ok"
    Lock #1, 1 To
End Function
'== TFile28
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File28() As String
    File28 = "ok"
    Lock 1
End Function
'== TFile29
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File29() As String
    File29 = "ok"
    Unlock #1, 1 To 5
End Function
'== TFile30
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File30() As String
    File30 = "ok"
    Width #1
End Function
'== TFile31
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File31() As String
    File31 = "ok"
    Width 1, 5
End Function
'== TFile32
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File32() As String
    File32 = "ok"
    Open "x" For Input Access Read Shared As #1 Len = 5
End Function
'== TFile33
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File33() As String
    File33 = "ok"
    Open "x" For Input Access Nope As #1
End Function
'== TFile34
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File34() As String
    File34 = "ok"
    Open "x" For Input Lock Nope As #1
End Function
'== TFile35
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File35() As String
    File35 = "ok"
    Open "x" For Output Access Read As #1
End Function
'== TFile36
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File36() As String
    File36 = "ok"
    Open "x" For Input Access Write As #1
End Function
'== TFile37
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File37() As String
    File37 = "ok"
    Open "x" For Append Access Write As #1
End Function
'== TFile38
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File38() As String
    File38 = "ok"
    Dim a(3): Input #1, a
End Function
'== TFile39
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File39() As String
    File39 = "ok"
    Dim a(3): Input #1, a(1)
End Function
'== TFile40
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File40() As String
    File40 = "ok"
    Dim r As Rec: Input #1, r
End Function
'== TFile41
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File41() As String
    File41 = "ok"
    Dim c As New Collection: Input #1, c
End Function
'== TFile42
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File42() As String
    File42 = "ok"
    Dim r As Rec: Put #1, , r
End Function
'== TFile43
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File43() As String
    File43 = "ok"
    Dim a(3) As Long: Put #1, , a
End Function
'== TFile44
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File44() As String
    File44 = "ok"
    Dim a() As Rec: Get #1, , a
End Function
'== TFile45
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File45() As String
    File45 = "ok"
    Dim c As New Collection: Print #1, c
End Function
'== TFile46
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File46() As String
    File46 = "ok"
    Print #1, Nothing
End Function
'== TFile47
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File47() As String
    File47 = "ok"
    Dim r As Rec: Print #1, r
End Function
'== TFile48
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File48() As String
    File48 = "ok"
    LSet r = r
End Function
'== TFile49
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File49() As String
    File49 = "ok"
    Dim r As Rec, o As Other: LSet r = o
End Function
'== TFile50
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File50() As String
    File50 = "ok"
    Dim r As Rec: LSet r = 5
End Function
'== TFile51
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File51() As String
    File51 = "ok"
    Dim s As String: LSet s = 5
End Function
'== TFile52
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File52() As String
    File52 = "ok"
    Dim n As Long: LSet n = 5
End Function
'== TFile53
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File53() As String
    File53 = "ok"
    Dim s As String: RSet s = "a"
End Function
'== TFile54
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File54() As String
    File54 = "ok"
    Dim r As Rec: RSet r = r
End Function
'== TFile55
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File55() As String
    File55 = "ok"
    Dim v: LSet v = "a"
End Function
'== TFile56
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File56() As String
    File56 = "ok"
    Dim s As String * 5: LSet s = "a"
End Function
'== TFile57
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File57() As String
    File57 = "ok"
    Dim v: Mid(v, 1) = "a"
End Function
'== TFile58
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File58() As String
    File58 = "ok"
    Dim n As Long: Mid(n, 1) = "a"
End Function
'== TFile59
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File59() As String
    File59 = "ok"
    Kill
End Function
'== TFile60
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File60() As String
    File60 = "ok"
    Kill "x", 5
End Function
'== TFile61
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File61() As String
    File61 = "ok"
    ChDir
End Function
'== TFile62
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File62() As String
    File62 = "ok"
    FileCopy "a"
End Function
'== TFile63
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File63() As String
    File63 = "ok"
    Reset 5
End Function
'== TFile64
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File64() As String
    File64 = "ok"
    SetAttr "a"
End Function
'== TFile65
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File65() As String
    File65 = "ok"
    Dim n As Long: Line Input #1, n
End Function
'== TFile66
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File66() As String
    File66 = "ok"
    Dim v: Line Input #1, v
End Function
'== TFile67
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File67() As String
    File67 = "ok"
    Dim s As String * 5: Line Input #1, s
End Function
'== TFile68
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File68() As String
    File68 = "ok"
    Dim x: x = EOF(#1)
End Function
'== TFile69
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File69() As String
    File69 = "ok"
    Dim x: x = EOF 1
End Function
'== TFile70
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File70() As String
    File70 = "ok"
    Dim x: x = FreeFile#
End Function
'== TFile71
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File71() As String
    File71 = "ok"
    Input #1, 5
End Function
'== TFile72
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File72() As String
    File72 = "ok"
    Get #1, , vbCr
End Function
'== TFile73
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File73() As String
    File73 = "ok"
    Dim n: Get #1, , n + 1
End Function
'== TFile74
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File74() As String
    File74 = "ok"
    Const c = 5: Get #1, , c
End Function
'== TFile75
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function File75() As String
    File75 = "ok"
    Const c = 5: Input #1, c
End Function
