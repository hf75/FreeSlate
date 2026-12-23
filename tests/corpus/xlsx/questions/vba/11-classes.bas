' Compiled one by one: every module is a program of its own, with those whose names begin with its name and "_".
' What does not compile answers with the words of Excel's message; what does, with "ok".
'== TClass1
Option Explicit
Public Function Class1() As String
    Class1 = "ok"
    Dim c As New TClass1_C
End Function
'== TClass1_C class
Public Type T
x As Long
End Type
'== TClass2
Option Explicit
Public Function Class2() As String
    Class2 = "ok"
    Dim c As New TClass2_C
End Function
'== TClass2_C class
Private Type T
x As Long
End Type
'== TClass3
Option Explicit
Public Function Class3() As String
    Class3 = "ok"
    Dim c As New TClass3_C
End Function
'== TClass3_C class
Public Const x = 1
'== TClass4
Option Explicit
Public Function Class4() As String
    Class4 = "ok"
    Dim c As New TClass4_C
End Function
'== TClass4_C class
Private Const x = 1
'== TClass5
Option Explicit
Public Function Class5() As String
    Class5 = "ok"
    Dim c As New TClass5_C
End Function
'== TClass5_C class
Const x = 1
'== TClass6
Option Explicit
Public Function Class6() As String
    Class6 = "ok"
    Dim c As New TClass6_C
End Function
'== TClass6_C class
Public a(5)
'== TClass7
Option Explicit
Public Function Class7() As String
    Class7 = "ok"
    Dim c As New TClass7_C
End Function
'== TClass7_C class
Private a(5)
'== TClass8
Option Explicit
Public Function Class8() As String
    Class8 = "ok"
    Dim c As New TClass8_C
End Function
'== TClass8_C class
Dim a(5)
'== TClass9
Option Explicit
Public Function Class9() As String
    Class9 = "ok"
    Dim c As New TClass9_C
End Function
'== TClass9_C class
Public a() As Long
'== TClass10
Option Explicit
Public Function Class10() As String
    Class10 = "ok"
    Dim c As New TClass10_C
End Function
'== TClass10_C class
Public s As String * 5
'== TClass11
Option Explicit
Public Function Class11() As String
    Class11 = "ok"
    Dim c As New TClass11_C
End Function
'== TClass11_C class
Public Declare PtrSafe Sub F Lib "x" ()
'== TClass12
Option Explicit
Public Function Class12() As String
    Class12 = "ok"
    Dim c As New TClass12_C
End Function
'== TClass12_C class
Private Declare PtrSafe Sub F Lib "x" ()
'== TClass13
Option Explicit
Public Function Class13() As String
    Class13 = "ok"
    Dim c As New TClass13_C
End Function
'== TClass13_C class
Declare PtrSafe Sub F Lib "x" ()
'== TClass14
Option Explicit
Public Function Class14() As String
    Class14 = "ok"
    Dim c As New TClass14_C
End Function
'== TClass14_C class
Public Enum E
a
End Enum
'== TClass15
Option Explicit
Public Function Class15() As String
    Class15 = "ok"
    Dim c As New TClass15_C
End Function
'== TClass15_C class
Global x
'== TClass16
Option Explicit
Public Function Class16() As String
    Class16 = "ok"
    Dim c As New TClass16_C
End Function
'== TClass16_C class
Option Private Module
'== TClass17
Option Explicit
Public Function Class17() As String
    Class17 = "ok"
    Dim c As New TClass17_C
End Function
'== TClass17_C class
Public x As New Collection
'== TClass18
Option Explicit
Public Function Class18() As String
    Class18 = "ok"
    Dim c As New TClass18_C
End Function
'== TClass18_C class
Public WithEvents x As Collection
'== TClass19
Option Explicit
Public Function Class19() As String
    Class19 = "ok"
    Dim c As New TClass19_C
End Function
'== TClass19_C class
Public WithEvents x As Object
'== TClass20
Option Explicit
Public Function Class20() As String
    Class20 = "ok"
    Dim c As New TClass20_C
End Function
'== TClass20_C class
Public WithEvents x As TClass20_C
Event E()
'== TClass21
Option Explicit
Public Function Class21() As String
    Class21 = "ok"
    Dim c As New TClass21_C
End Function
'== TClass21_C class
Public WithEvents x As New TClass21_C
Event E()
'== TClass22
Option Explicit
Public Function Class22() As String
    Class22 = "ok"
    Dim c As New TClass22_C
End Function
'== TClass22_C class
Public WithEvents x(5) As TClass22_C
Event E()
'== TClass23
Option Explicit
Public Function Class23() As String
    Class23 = "ok"
    Dim c As New TClass23_C
End Function
'== TClass23_C class
Public WithEvents x
Event E()
'== TClass24
Option Explicit
Public Function Class24() As String
    Class24 = "ok"
    Dim c As New TClass24_C
End Function
'== TClass24_C class
Public WithEvents x As TClass24_D
'== TClass24_D class
Public a
'== TClass25
Option Explicit
Public Function Class25() As String
    Class25 = "ok"
    Dim c As New TClass25_C
End Function
'== TClass25_C class
Event E()
Event E()
'== TClass26
Option Explicit
Public Function Class26() As String
    Class26 = "ok"
    Dim c As New TClass26_C
End Function
'== TClass26_C class
Event E(Optional a)
'== TClass27
Option Explicit
Public Function Class27() As String
    Class27 = "ok"
    Dim c As New TClass27_C
End Function
'== TClass27_C class
Event E(ParamArray a())
'== TClass28
Option Explicit
Public Function Class28() As String
    Class28 = "ok"
    Dim c As New TClass28_C
End Function
'== TClass28_C class
Event E(a As Long, ByVal b)
'== TClass29
Option Explicit
Public Function Class29() As String
    Class29 = "ok"
    Dim c As New TClass29_C
End Function
'== TClass29_C class
Private Event E()
'== TClass30
Option Explicit
Public Function Class30() As String
    Class30 = "ok"
    Dim c As New TClass30_C
End Function
'== TClass30_C class
Event E_F()
'== TClass31
Option Explicit
Public Function Class31() As String
    Class31 = "ok"
    Dim c As New TClass31_C
End Function
'== TClass31_C class
Event E() As Long
'== TClass32
Option Explicit
Public Function Class32() As String
    Class32 = "ok"
    Dim c As New TClass32_C
End Function
'== TClass32_C class
Event E
'== TClass33
Option Explicit
Public Function Class33() As String
    Class33 = "ok"
    Dim c As New TClass33_C
End Function
'== TClass33_C class
Event E()
Sub F(): RaiseEvent E: End Sub
'== TClass34
Option Explicit
Public Function Class34() As String
    Class34 = "ok"
    Dim c As New TClass34_C
End Function
'== TClass34_C class
Event E()
Sub F(): RaiseEvent Nope: End Sub
'== TClass35
Option Explicit
Public Function Class35() As String
    Class35 = "ok"
    Dim c As New TClass35_C: c.F
End Function
'== TClass35_C class
Event E()
Sub F(): RaiseEvent Nope: End Sub
'== TClass36
Option Explicit
Public Function Class36() As String
    Class36 = "ok"
    Dim c As New TClass36_C: c.F
End Function
'== TClass36_C class
Event E()
Sub F(): RaiseEvent E(1): End Sub
'== TClass37
Option Explicit
Public Function Class37() As String
    Class37 = "ok"
    Dim c As New TClass37_C: c.F
End Function
'== TClass37_C class
Event E(a)
Sub F(): RaiseEvent E: End Sub
'== TClass38
Option Explicit
Public Function Class38() As String
    Class38 = "ok"
    Dim c As New TClass38_C: c.F
End Function
'== TClass38_C class
Event E(a As Long)
Sub F(): Dim i As Integer: RaiseEvent E(i): End Sub
'== TClass39
Option Explicit
Public Function Class39() As String
    Class39 = "ok"
    Dim c As New TClass39_C: c.F
End Function
'== TClass39_C class
Event E(a)
Sub F(): RaiseEvent E(a:=1): End Sub
'== TClass40
Option Explicit
Public Function Class40() As String
    Class40 = "ok"
    Dim c As New TClass40_C: c.F
End Function
'== TClass40_C class
Event E(a)
Sub F(): RaiseEvent E 1: End Sub
'== TClass41
Option Explicit
Public Function Class41() As String
    Class41 = "ok"
    Dim c As New TClass41_C: c.F
End Function
'== TClass41_C class
Event E(a)
Sub F(): E 1: End Sub
'== TClass42
Option Explicit
Public Function Class42() As String
    Class42 = "ok"
    Dim c As New TClass42_C: c.F
End Function
'== TClass42_C class
Event E(a)
Sub F(): RaiseEvent TClass42_C.E(1): End Sub
'== TClass43
Option Explicit
Public Function Class43() As String
    Class43 = "ok"
    Dim c As New TClass43_C
End Function
'== TClass43_C class
Implements TClass43_I
'== TClass43_I class
Sub A(): End Sub
'== TClass44
Option Explicit
Public Function Class44() As String
    Class44 = "ok"
    Dim c As New TClass44_C
End Function
'== TClass44_C class
Implements TClass44_I
Private Sub TClass44_I_A(): End Sub
'== TClass44_I class
Sub A(): End Sub
'== TClass45
Option Explicit
Public Function Class45() As String
    Class45 = "ok"
    Dim c As New TClass45_C
End Function
'== TClass45_C class
Implements TClass45_I
Private Sub I_A(): End Sub
'== TClass45_I class
Sub A(): End Sub
'== TClass46
Option Explicit
Public Function Class46() As String
    Class46 = "ok"
    Dim c As New TClass46_C
End Function
'== TClass46_C class
Implements Nope
'== TClass47
Option Explicit
Public Function Class47() As String
    Class47 = "ok"
    Dim c As New TClass47_C
End Function
'== TClass47_C class
Implements TClass47_I
Implements TClass47_I
Private Sub TClass47_I_A(): End Sub
'== TClass47_I class
Sub A(): End Sub
'== TClass48
Option Explicit
Public Function Class48() As String
    Class48 = "ok"
    Dim c As New TClass48_C
End Function
'== TClass48_C class
Implements Collection
'== TClass49
Option Explicit
Public Function Class49() As String
    Class49 = "ok"
    Dim c As New TClass49_C
End Function
'== TClass49_C class
Implements ErrObject
'== TClass50
Option Explicit
Public Function Class50() As String
    Class50 = "ok"
    Dim c As New TClass50_C
End Function
'== TClass50_C class
Implements Long
'== TClass51
Option Explicit
Public Function Class51() As String
    Class51 = "ok"
    Dim c As New TClass51_C
End Function
'== TClass51_C class
Implements TClass51_I
Private Sub TClass51_I_A(x): End Sub
'== TClass51_I class
Sub A(): End Sub
'== TClass52
Option Explicit
Public Function Class52() As String
    Class52 = "ok"
    Dim c As New TClass52_C
End Function
'== TClass52_C class
Implements TClass52_I
Private Function TClass52_I_A(): End Function
'== TClass52_I class
Sub A(): End Sub
'== TClass53
Option Explicit
Public Function Class53() As String
    Class53 = "ok"
    Dim c As New TClass53_C
End Function
'== TClass53_C class
Implements TClass53_I
Private Sub TClass53_I_A(ByVal x): End Sub
'== TClass53_I class
Sub A(x): End Sub
'== TClass54
Option Explicit
Public Function Class54() As String
    Class54 = "ok"
    Dim c As New TClass54_C
End Function
'== TClass54_C class
Implements TClass54_I
Private Sub TClass54_I_A(y): End Sub
'== TClass54_I class
Sub A(x): End Sub
'== TClass55
Option Explicit
Public Function Class55() As String
    Class55 = "ok"
    Dim c As New TClass55_C
End Function
'== TClass55_C class
Implements TClass55_I
Private Sub TClass55_I_A(x As Long): End Sub
'== TClass55_I class
Sub A(x): End Sub
'== TClass56
Option Explicit
Public Function Class56() As String
    Class56 = "ok"
    Dim c As New TClass56_C
End Function
'== TClass56_C class
Implements TClass56_I
Private Function TClass56_I_A() As Long: End Function
'== TClass56_I class
Function A() As String: End Function
'== TClass57
Option Explicit
Public Function Class57() As String
    Class57 = "ok"
    Dim c As New TClass57_C
End Function
'== TClass57_C class
Implements TClass57_I
Public Sub TClass57_I_A(): End Sub
'== TClass57_I class
Sub A(): End Sub
'== TClass58
Option Explicit
Public Function Class58() As String
    Class58 = "ok"
    Dim c As New TClass58_C
End Function
'== TClass58_C class
Implements TClass58_I
Private Sub TClass58_I_A(): End Sub
Private Sub TClass58_I_B(): End Sub
'== TClass58_I class
Sub A(): End Sub
'== TClass59
Option Explicit
Public Function Class59() As String
    Class59 = "ok"
    Dim c As New TClass59_C
End Function
'== TClass59_C class
Implements TClass59_I
Private Property Get TClass59_I_V() As Long: End Property
'== TClass59_I class
Public V As Long
'== TClass60
Option Explicit
Public Function Class60() As String
    Class60 = "ok"
    Dim c As New TClass60_C
End Function
'== TClass60_C class
Implements TClass60_I
Private Property Get TClass60_I_V() As Long: End Property
Private Property Let TClass60_I_V(ByVal x As Long): End Property
'== TClass60_I class
Public V As Long
'== TClass61
Option Explicit
Public Function Class61() As String
    Class61 = "ok"
    Dim c As New TClass61_C
End Function
'== TClass61_C class
Implements TClass61_I
Private Property Get TClass61_I_V() As Variant: End Property
Private Property Let TClass61_I_V(ByVal x As Variant): End Property
Private Property Set TClass61_I_V(ByVal x As Variant): End Property
'== TClass61_I class
Public V
'== TClass62
Option Explicit
Public Function Class62() As String
    Class62 = "ok"
    Dim c As New TClass62_C
End Function
'== TClass62_C class
Implements TClass62_I
Private Property Get TClass62_I_V() As Variant: End Property
Private Property Let TClass62_I_V(ByVal x As Variant): End Property
'== TClass62_I class
Public V
'== TClass63
Option Explicit
Public Function Class63() As String
    Class63 = "ok"
    Dim c As New TClass63_C
End Function
'== TClass63_C class
Implements TClass63_I
Private Property Get TClass63_I_V() As Object: End Property
Private Property Set TClass63_I_V(ByVal x As Object): End Property
'== TClass63_I class
Public V As Object
'== TClass64
Option Explicit
Public Function Class64() As String
    Class64 = "ok"
    Dim c As New TClass64_C: c.TClass64_I_A
End Function
'== TClass64_C class
Implements TClass64_I
Private Sub TClass64_I_A(): End Sub
Sub X(): End Sub
'== TClass64_I class
Sub A(): End Sub
'== TClass65
Option Explicit
Public Function Class65() As String
    Class65 = "ok"
    Dim i As TClass65_I: Set i = New TClass65_C: i.A
End Function
'== TClass65_C class
Implements TClass65_I
Private Sub TClass65_I_A(): End Sub
'== TClass65_I class
Sub A(): End Sub
'== TClass66
Option Explicit
Public Function Class66() As String
    Class66 = "ok"
    Dim i As TClass66_I: Set i = New TClass66_C: i.A
End Function
'== TClass66_C class
Private Sub TClass66_I_A(): End Sub
'== TClass66_I class
Sub A(): End Sub
'== TClass67
Option Explicit
Public Function Class67() As String
    Class67 = "ok"
    Dim c As New TClass67_C
End Function
'== TClass67_C class
Implements TClass67_I
Implements TClass67_J
Private Sub TClass67_I_A(): End Sub
'== TClass67_I class
Sub A(): End Sub
'== TClass67_J class
Implements TClass67_I
Private Sub TClass67_I_A(): End Sub
'== TClass68
Option Explicit
Public Function Class68() As String
    Class68 = "ok"
    Dim c As New TClass68_C
End Function
'== TClass68_C class
Implements TClass68_I
'== TClass68_I class
Private Sub A(): End Sub
'== TClass69
Option Explicit
Public Function Class69() As String
    Class69 = "ok"
    Dim c As New TClass69_C
End Function
'== TClass69_C class
Implements TClass69_C
'== TClass70
Option Explicit
Public Function Class70() As String
    Class70 = "ok"
    Dim c As New TClass70_C
End Function
'== TClass70_C class
Private WithEvents x As TClass70_D
Private Sub x_E(): End Sub
'== TClass70_D class
Event E()
'== TClass71
Option Explicit
Public Function Class71() As String
    Class71 = "ok"
    Dim c As New TClass71_C
End Function
'== TClass71_C class
Private WithEvents x As TClass71_D
Private Sub x_E(a): End Sub
'== TClass71_D class
Event E()
'== TClass72
Option Explicit
Public Function Class72() As String
    Class72 = "ok"
    Dim c As New TClass72_C
End Function
'== TClass72_C class
Private WithEvents x As TClass72_D
Private Sub x_E(ByVal a): End Sub
'== TClass72_D class
Event E(a)
'== TClass73
Option Explicit
Public Function Class73() As String
    Class73 = "ok"
    Dim c As New TClass73_C
End Function
'== TClass73_C class
Private WithEvents x As TClass73_D
Private Sub x_E(b): End Sub
'== TClass73_D class
Event E(a)
'== TClass74
Option Explicit
Public Function Class74() As String
    Class74 = "ok"
    Dim c As New TClass74_C
End Function
'== TClass74_C class
Private WithEvents x As TClass74_D
Private Sub x_E(a As Long): End Sub
'== TClass74_D class
Event E(a)
'== TClass75
Option Explicit
Public Function Class75() As String
    Class75 = "ok"
    Dim c As New TClass75_C
End Function
'== TClass75_C class
Private WithEvents x As TClass75_D
Private Function x_E(): End Function
'== TClass75_D class
Event E()
'== TClass76
Option Explicit
Public Function Class76() As String
    Class76 = "ok"
    Dim c As New TClass76_C
End Function
'== TClass76_C class
Private WithEvents x As TClass76_D
Private Sub x_Nope(a): End Sub
'== TClass76_D class
Event E()
'== TClass77
Option Explicit
Public Function Class77() As String
    Class77 = "ok"
    Dim c As New TClass77_C
End Function
'== TClass77_C class
Private WithEvents x As TClass77_D
Private Property Get x_E(): End Property
'== TClass77_D class
Event E()
'== TClass78
Option Explicit
Public Function Class78() As String
    Class78 = "ok"
    Dim c As New TClass78_C
End Function
'== TClass78_C class
Private Sub Class_Initialize(x): End Sub
'== TClass79
Option Explicit
Public Function Class79() As String
    Class79 = "ok"
    Dim c As New TClass79_C
End Function
'== TClass79_C class
Private Function Class_Initialize(): End Function
'== TClass80
Option Explicit
Public Function Class80() As String
    Class80 = "ok"
    Dim c As New TClass80_C: c.Class_Initialize
End Function
'== TClass80_C class
Public Sub Class_Initialize(): End Sub
'== TClass81
Option Explicit
Public Function Class81() As String
    Class81 = "ok"
    Dim c As New TClass81_C
End Function
'== TClass81_C class
Private Sub Class_Terminate(x): End Sub
'== TClass82
Option Explicit
Public Function Class82() As String
    Class82 = "ok"
    Dim c As New TClass82_C
End Function
'== TClass82_C class
Private Sub Class_Nope(x): End Sub
'== TClass83
Option Explicit
Public Type R
a As Long
End Type
Public Function Class83() As String
    Class83 = "ok"
    Dim c As New TClass83_C
End Function
'== TClass83_C class
Public Sub F(r As R): End Sub
'== TClass84
Option Explicit
Public Type R
a As Long
End Type
Public Function Class84() As String
    Class84 = "ok"
    Dim c As New TClass84_C
End Function
'== TClass84_C class
Public Function F() As R: End Function
'== TClass85
Option Explicit
Public Type R
a As Long
End Type
Public Function Class85() As String
    Class85 = "ok"
    Dim c As New TClass85_C
End Function
'== TClass85_C class
Public r As R
'== TClass86
Option Explicit
Public Type R
a As Long
End Type
Public Function Class86() As String
    Class86 = "ok"
    Dim c As New TClass86_C
End Function
'== TClass86_C class
Private r As R
'== TClass87
Option Explicit
Public Type R
a As Long
End Type
Public Function Class87() As String
    Class87 = "ok"
    Dim c As New TClass87_C
End Function
'== TClass87_C class
Friend Sub F(r As R): End Sub
'== TClass88
Option Explicit
Public Type R
a As Long
End Type
Public Function Class88() As String
    Class88 = "ok"
    Dim c As New TClass88_C
End Function
'== TClass88_C class
Private Sub F(r As R): End Sub
'== TClass89
Option Explicit
Public Function Class89() As String
    Class89 = "ok"
    Dim c As New TClass89_C
End Function
'== TClass89_C class
Private Type R
a As Long
End Type
Public Sub F(r As R): End Sub
'== TClass90
Option Explicit
Public Function Class90() As String
    Class90 = "ok"
    Dim c As New TClass90_C
End Function
'== TClass90_C class
Private Type R
a As Long
End Type
Friend Sub F(r As R): End Sub
'== TClass91
Option Explicit
Public Function Class91() As String
    Class91 = "ok"
    Dim c As New TClass91_C
End Function
'== TClass91_C class
Private Type R
a As Long
End Type
Public r As R
'== TClass92
Option Explicit
Public Function Class92() As String
    Class92 = "ok"
    Dim c As New TClass92_C
End Function
'== TClass92_C class
Private Enum R
a
End Enum
Public Sub F(r As R): End Sub
'== TClass93
Option Explicit
Public Function Class93() As String
    Class93 = "ok"
    Dim c As New TClass93_C: c.F
End Function
'== TClass93_C class
Public Property Get P(): End Property
Sub F(): Me.P = 5: End Sub
'== TClass94
Option Explicit
Public Function Class94() As String
    Class94 = "ok"
    Dim c As New TClass94_C: c.F
End Function
'== TClass94_C class
Sub F(): Set Me = Nothing: End Sub
'== TClass95
Option Explicit
Public Function Class95() As String
    Class95 = "ok"
    Dim c As New TClass95_C: c.F
End Function
'== TClass95_C class
Sub F(): Me = 5: End Sub
'== TClass96
Option Explicit
Public Function Class96() As String
    Class96 = "ok"
    Dim c As New TClass96_C: c.F
End Function
'== TClass96_C class
Sub F(): Dim x: x = Me: End Sub
'== TClass97
Option Explicit
Public Function Class97() As String
    Class97 = "ok"
    Dim c As New TClass97_C: c.F
End Function
'== TClass97_C class
Sub F(): Me.Nope: End Sub
'== TClass98
Option Explicit
Public Function Class98() As String
    Class98 = "ok"
    Dim c As New TClass98_C: c.F
End Function
'== TClass98_C class
Private x: Sub F(): Me.x = 5: End Sub
'== TClass99
Option Explicit
Public Function Class99() As String
    Class99 = "ok"
    Dim c As New TClass99_C: c.F
End Function
'== TClass99_C class
Private Sub G(): End Sub
Sub F(): Me.G: End Sub
'== TClass100
Option Explicit
Public Function Class100() As String
    Class100 = "ok"
    Dim c As New TClass100_C: c.F
End Function
'== TClass100_C class
Sub F(): Lpt AddressOf G: End Sub
Sub G(): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TClass101
Option Explicit
Public Function Class101() As String
    Class101 = "ok"
    Dim c As New TClass101_C
End Function
'== TClass101_C class
Sub F()
x = 
End Sub
'== TClass102
Option Explicit
Public Function Class102() As String
    Class102 = "ok"
    Dim c As TClass102_C
End Function
'== TClass102_C class
Sub F()
x = 
End Sub
'== TClass103
Option Explicit
Public Function Class103() As String
    Class103 = "ok"
    Dim c As New TClass103_C
End Function
'== TClass103_C class
Sub F()
Nope
End Sub
'== TClass104
Option Explicit
Public Function Class104() As String
    Class104 = "ok"
    Dim c As New TClass104_C
End Function
'== TClass104_C class
Sub F()
Dim i
For i = 1 To 2
End Sub
'== TClass105
Option Explicit
Public Function Class105() As String
    Class105 = "ok"
    Dim c As New TClass105_C
End Function
'== TClass105_C class
Dim x As Nope
'== TClass106
Option Explicit
Public Function Class106() As String
    Class106 = "ok"
    Dim c As TClass106_C
End Function
'== TClass106_C class
Dim x As Nope
'== TClass107
Option Explicit
Public Function Class107() As String
    Class107 = "ok"
End Function
'== TClass107_C class
Dim x As Nope
'== TClass108
Option Explicit
Public Function Class108() As String
    Class108 = "ok"
    Dim c As TClass108_C: Set c = New TClass108_C: Set c = c
End Function
'== TClass108_C class

'== TClass109
Option Explicit
Public Function Class109() As String
    Class109 = "ok"
    Dim c As New TClass109_C: c.F
End Function
'== TClass109_C class
Public Sub F(Optional r As TClass109_C, Optional s As Object): End Sub
'== TClass110
Option Explicit
Public Function Class110() As String
    Class110 = "ok"
    Dim c As New TClass110_C
End Function
'== TClass110_C class
Static Property Get P(): End Property
'== TClass111
Option Explicit
Public Function Class111() As String
    Class111 = "ok"
    Dim c As New TClass111_C: c.x = 1
End Function
'== TClass111_C class
DefInt A-Z
Public x
'== TClass112
Option Explicit
Public Function Class112() As String
    Class112 = "ok"
    Dim c As New TClass112_C
End Function
'== TClass112_C class
Friend x
'== TClass113
Option Explicit
Public Function Class113() As String
    Class113 = "ok"
    Dim c As New TClass113_C, x: x = c.P
End Function
'== TClass113_C class
Friend Property Get P(): End Property
'== TClass114
Option Explicit
Public Function Class114() As String
    Class114 = "ok"
    Dim c As Object, x: Set c = New TClass114_C: x = c.P
End Function
'== TClass114_C class
Friend Property Get P(): End Property
'== TClass115
Option Explicit
Public Function Class115() As String
    Class115 = "ok"
    Dim c As New TClass115_C
End Function
'== TClass115_C class
Public Sub New(): End Sub
'== TClass116
Option Explicit
Public Function Class116() As String
    Class116 = "ok"
    Dim c As New TClass116_C
End Function
'== TClass116_C class
Public Sub Me(): End Sub
'== TClass117
Option Explicit
Public Function Class117() As String
    Class117 = "ok"
    Dim c As New TClass117_C
End Function
'== TClass117_C class
Implements TClass117_I
Private Sub TClass117_I_A(): End Sub
'== TClass117_I class
Sub A(): End Sub
Event E()
'== TClass118
Option Explicit
Public Function Class118() As String
    Class118 = "ok"
    Dim c As New TClass118_C
End Function
'== TClass118_C class
Sub F(): End Sub
Implements TClass118_I
'== TClass118_I class

'== TClass119
Option Explicit
Public Function Class119() As String
    Class119 = "ok"
    Dim c As New TClass119_C
End Function
'== TClass119_C class
Implements
'== TClass120
Option Explicit
Public Function Class120() As String
    Class120 = "ok"
    Dim c As New TClass120_C
End Function
'== TClass120_C class
Implements TClass120_I, TClass120_J
'== TClass120_I class

'== TClass120_J class

'== TClass121
Option Explicit
Public Function Class121() As String
    Class121 = "ok"
    Dim c As New TClass121_C: c.x = 1.5
End Function
'== TClass121_C class
Public x%, y As Long, z
'== TClass122
Option Explicit
Public Function Class122() As String
    Class122 = "ok"
    Dim c As New TClass122_C: c.F
End Function
'== TClass122_C class
Sub F(): Class_Initialize: End Sub
Private Sub Class_Initialize(): End Sub
'== TClass123
Option Explicit
Public Function Class123() As String
    Class123 = "ok"
    Dim c As New TClass123_C
End Function
'== TClass123_C class
Private Sub Class_Initialize: End Sub
'== TClass124
Option Explicit
Public Function Class124() As String
    Class124 = "ok"
    Dim c As New TClass124_C
End Function
'== TClass124_C class
Event E(a() As Long, b As Collection)
'== TClass125
Option Explicit
Public Function Class125() As String
    Class125 = "ok"
    Dim c As New TClass125_C
End Function
'== TClass125_C class
Event E(a As String * 5)
'== TClass126
Option Explicit
Public Type R
a As Long
End Type
Public Function Class126() As String
    Class126 = "ok"
    Dim c As New TClass126_C
End Function
'== TClass126_C class
Event E(a As R)
'== TClass127
Option Explicit
Public Function Class127() As String
    Class127 = "ok"
    Dim c As New TClass127_C
End Function
'== TClass127_C class
Event E(a, a)
'== TClass128
Option Explicit
Public Function Class128() As String
    Class128 = "ok"
    Dim c As New TClass128_C
End Function
'== TClass128_C class
Public Event E(), F()
'== TClass129
Option Explicit
Public Function Class129() As String
    Class129 = "ok"
    Dim c As New TClass129_C
End Function
'== TClass129_C class
Event E()
Sub E(): End Sub
'== TClass130
Option Explicit
Public Function Class130() As String
    Class130 = "ok"
    Dim c As New TClass130_C
End Function
'== TClass130_C class
Event E()
Public E
'== TClass131
Option Explicit
Public Function Class131() As String
    Class131 = "ok"
    Dim c As New TClass131_C: c.F
End Function
'== TClass131_C class
Event E()
Sub F(): RaiseEvent E(): End Sub
