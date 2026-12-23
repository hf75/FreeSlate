' Compiled one by one: every module is a program of its own, with those whose names begin with its name and "_".
' What does not compile answers with the words of Excel's message; what does, with "ok".
'== TContract1
Option Explicit
Public Function Contract1() As String
    Contract1 = "ok"
    Dim c As New TContract1_C
End Function
'== TContract1_C class
Implements TContract1_I
Private Property Get TContract1_I_V() As Variant: End Property
Private Property Let TContract1_I_V(ByVal x As Variant): End Property
Private Property Set TContract1_I_V(x As Variant): End Property
'== TContract1_I class
Public V
'== TContract2
Option Explicit
Public Function Contract2() As String
    Contract2 = "ok"
    Dim c As New TContract2_C
End Function
'== TContract2_C class
Implements TContract2_I
Private Property Get TContract2_I_V() As Variant: End Property
Private Property Let TContract2_I_V(x As Variant): End Property
Private Property Set TContract2_I_V(ByVal x As Variant): End Property
'== TContract2_I class
Public V
'== TContract3
Option Explicit
Public Function Contract3() As String
    Contract3 = "ok"
    Dim c As New TContract3_C
End Function
'== TContract3_C class
Implements TContract3_I
Private Property Get TContract3_I_V() As Variant: End Property
Private Property Let TContract3_I_V(x As Variant): End Property
Private Property Set TContract3_I_V(x As Variant): End Property
'== TContract3_I class
Public V
'== TContract4
Option Explicit
Public Function Contract4() As String
    Contract4 = "ok"
    Dim c As New TContract4_C
End Function
'== TContract4_C class
Implements TContract4_I
Private Property Get TContract4_I_V() As Variant: End Property
Private Property Let TContract4_I_V(ByVal x As Variant): End Property
Private Property Set TContract4_I_V(ByVal x As Object): End Property
'== TContract4_I class
Public V
'== TContract5
Option Explicit
Public Function Contract5() As String
    Contract5 = "ok"
    Dim c As New TContract5_C
End Function
'== TContract5_C class
Implements TContract5_I
Private Property Get TContract5_I_V() As String: End Property
Private Property Let TContract5_I_V(ByVal x As String): End Property
'== TContract5_I class
Public V As String
'== TContract6
Option Explicit
Public Function Contract6() As String
    Contract6 = "ok"
    Dim c As New TContract6_C
End Function
'== TContract6_C class
Implements TContract6_I
Private Property Get TContract6_I_V() As String: End Property
Private Property Let TContract6_I_V(x As String): End Property
'== TContract6_I class
Public V As String
'== TContract7
Option Explicit
Public Function Contract7() As String
    Contract7 = "ok"
    Dim c As New TContract7_C
End Function
'== TContract7_C class
Implements TContract7_I
Private Property Get TContract7_I_V() As Object: End Property
Private Property Set TContract7_I_V(x As Object): End Property
'== TContract7_I class
Public V As Object
'== TContract8
Option Explicit
Public Function Contract8() As String
    Contract8 = "ok"
    Dim c As New TContract8_C
End Function
'== TContract8_C class
Implements TContract8_I
Private Property Get TContract8_I_V() As Collection: End Property
Private Property Set TContract8_I_V(ByVal x As Collection): End Property
'== TContract8_I class
Public V As Collection
'== TContract9
Option Explicit
Public Function Contract9() As String
    Contract9 = "ok"
    Dim c As New TContract9_C
End Function
'== TContract9_C class
Implements TContract9_I
Private Property Get TContract9_I_V() As Collection: End Property
Private Property Set TContract9_I_V(x As Collection): End Property
'== TContract9_I class
Public V As Collection
'== TContract10
Option Explicit
Public Function Contract10() As String
    Contract10 = "ok"
    Dim c As New TContract10_C
End Function
'== TContract10_C class
Implements TContract10_I
Private Property Get TContract10_I_V() As Object: End Property
Private Property Set TContract10_I_V(ByVal x As Collection): End Property
'== TContract10_I class
Public V As Collection
'== TContract11
Option Explicit
Public Function Contract11() As String
    Contract11 = "ok"
    Dim c As New TContract11_C
End Function
'== TContract11_C class
Implements TContract11_I
Private Property Get TContract11_I_V() As Collection: End Property
Private Property Set TContract11_I_V(ByVal x As Collection): End Property
'== TContract11_I class
Public V As New Collection
'== TContract12
Option Explicit
Public Function Contract12() As String
    Contract12 = "ok"
    Dim c As New TContract12_C
End Function
'== TContract12_C class
Implements TContract12_I
Private Property Get TContract12_I_V() As Object: End Property
Private Property Let TContract12_I_V(ByVal x As Object): End Property
Private Property Set TContract12_I_V(ByVal x As Object): End Property
'== TContract12_I class
Public V As Object
'== TContract13
Option Explicit
Public Function Contract13() As String
    Contract13 = "ok"
    Dim c As New TContract13_C
End Function
'== TContract13_C class
Implements TContract13_I
Private Property Get TContract13_I_V() As Object: End Property
'== TContract13_I class
Public V As Object
'== TContract14
Option Explicit
Public Function Contract14() As String
    Contract14 = "ok"
    Dim c As New TContract14_C
End Function
'== TContract14_C class
Implements TContract14_I
Private Property Get TContract14_I_V() As Long: End Property
Private Property Let TContract14_I_V(ByVal x As Long): End Property
'== TContract14_I class
Property Get V() As Long: End Property
Property Let V(x As Long): End Property
'== TContract15
Option Explicit
Public Function Contract15() As String
    Contract15 = "ok"
    Dim c As New TContract15_C
End Function
'== TContract15_C class
Implements TContract15_I
Private Property Get TContract15_I_V() As Long: End Property
Private Property Let TContract15_I_V(x As Long): End Property
'== TContract15_I class
Property Get V() As Long: End Property
Property Let V(x As Long): End Property
'== TContract16
Option Explicit
Public Function Contract16() As String
    Contract16 = "ok"
    Dim c As New TContract16_C
End Function
'== TContract16_C class
Implements TContract16_I
Private Property Get TContract16_I_V() As Long: End Property
'== TContract16_I class
Property Get V() As Long: End Property
'== TContract17
Option Explicit
Public Function Contract17() As String
    Contract17 = "ok"
    Dim c As New TContract17_C
End Function
'== TContract17_C class
Implements TContract17_I
Private Property Get TContract17_I_V() As Long: End Property
Private Property Let TContract17_I_V(x As Long): End Property
'== TContract17_I class
Property Get V() As Long: End Property
'== TContract18
Option Explicit
Public Function Contract18() As String
    Contract18 = "ok"
    Dim c As New TContract18_C
End Function
'== TContract18_C class
Implements TContract18_I
Private Property Let TContract18_I_V(x As Long): End Property
'== TContract18_I class
Property Let V(x As Long): End Property
'== TContract19
Option Explicit
Public Function Contract19() As String
    Contract19 = "ok"
    Dim c As New TContract19_C
End Function
'== TContract19_C class
Implements TContract19_I
Private Sub TContract19_I_A(x As Long): End Sub
'== TContract19_I class
Public Enum E
a
End Enum
Sub A(x As E): End Sub
'== TContract20
Option Explicit
Public Function Contract20() As String
    Contract20 = "ok"
    Dim c As New TContract20_C
End Function
'== TContract20_C class
Implements TContract20_I
Private Sub TContract20_I_A(x As E): End Sub
'== TContract20_I class
Public Enum E
a
End Enum
Sub A(x As E): End Sub
'== TContract21
Option Explicit
Public Function Contract21() As String
    Contract21 = "ok"
    Dim c As New TContract21_C
End Function
'== TContract21_C class
Implements TContract21_I
Private Sub TContract21_I_A(x): End Sub
'== TContract21_I class
Sub A(Optional x): End Sub
'== TContract22
Option Explicit
Public Function Contract22() As String
    Contract22 = "ok"
    Dim c As New TContract22_C
End Function
'== TContract22_C class
Implements TContract22_I
Private Sub TContract22_I_A(Optional x): End Sub
'== TContract22_I class
Sub A(x): End Sub
'== TContract23
Option Explicit
Public Function Contract23() As String
    Contract23 = "ok"
    Dim c As New TContract23_C
End Function
'== TContract23_C class
Implements TContract23_I
Private Sub TContract23_I_A(Optional x = 6): End Sub
'== TContract23_I class
Sub A(Optional x = 5): End Sub
'== TContract24
Option Explicit
Public Function Contract24() As String
    Contract24 = "ok"
    Dim c As New TContract24_C
End Function
'== TContract24_C class
Implements TContract24_I
Private Sub TContract24_I_A(ParamArray x()): End Sub
'== TContract24_I class
Sub A(ParamArray x()): End Sub
'== TContract25
Option Explicit
Public Function Contract25() As String
    Contract25 = "ok"
    Dim c As New TContract25_C
End Function
'== TContract25_C class
Implements TContract25_I
Private Sub TContract25_I_A(x()): End Sub
'== TContract25_I class
Sub A(ParamArray x()): End Sub
'== TContract26
Option Explicit
Public Function Contract26() As String
    Contract26 = "ok"
    Dim c As New TContract26_C
End Function
'== TContract26_C class
Implements TContract26_I
Private Function TContract26_I_A() As Variant: End Function
'== TContract26_I class
Function A(): End Function
'== TContract27
Option Explicit
Public Function Contract27() As String
    Contract27 = "ok"
    Dim c As New TContract27_C
End Function
'== TContract27_C class
Implements TContract27_I
Private Sub TContract27_I_A(x() As Long): End Sub
'== TContract27_I class
Sub A(x() As Long): End Sub
'== TContract28
Option Explicit
Public Function Contract28() As String
    Contract28 = "ok"
    Dim c As New TContract28_C
End Function
'== TContract28_C class
Implements TContract28_I
Private Sub TContract28_I_A(x): End Sub
'== TContract28_I class
Sub A(x() As Long): End Sub
'== TContract29
Option Explicit
Public Function Contract29() As String
    Contract29 = "ok"
    Dim c As New TContract29_C
End Function
'== TContract29_C class
Implements TContract29_I
Private Sub TContract29_I_A(x As TContract29_C): End Sub
'== TContract29_I class
Sub A(x As TContract29_C): End Sub
'== TContract30
Option Explicit
Public Function Contract30() As String
    Contract30 = "ok"
    Dim c As New TContract30_C
End Function
'== TContract30_C class
Implements TContract30_I
Private Sub TContract30_I_A(x As Collection): End Sub
'== TContract30_I class
Sub A(x As Object): End Sub
'== TContract31
Option Explicit
Public Function Contract31() As String
    Contract31 = "ok"
    Dim c As New TContract31_C
End Function
'== TContract31_C class
Implements TContract31_I

'== TContract31_I class
Private Sub Class_Initialize(): End Sub
'== TContract32
Option Explicit
Public Function Contract32() As String
    Contract32 = "ok"
    Dim c As New TContract32_C
End Function
'== TContract32_C class
Implements TContract32_I

'== TContract32_I class
Public Sub Class_Initialize(): End Sub
'== TContract33
Option Explicit
Public Function Contract33() As String
    Contract33 = "ok"
    Dim c As New TContract33_C
End Function
'== TContract33_C class
Implements TContract33_I

'== TContract33_I class
Friend Sub A(): End Sub
'== TContract34
Option Explicit
Public Function Contract34() As String
    Contract34 = "ok"
    Dim c As New TContract34_C
End Function
'== TContract34_C class
Implements TContract34_I
Private Sub TContract34_I_A_B(): End Sub
'== TContract34_I class
Sub A_B(): End Sub
'== TContract35
Option Explicit
Public Function Contract35() As String
    Contract35 = "ok"
    Dim c As New TContract35_C
End Function
'== TContract35_C class
Implements TContract35_I
Private x
'== TContract35_I class
Public A_B
'== TContract36
Option Explicit
Public Function Contract36() As String
    Contract36 = "ok"
    Dim c As New TContract36_C
End Function
'== TContract36_C class
Implements TContract36_I

'== TContract36_I class

'== TContract37
Option Explicit
Public Function Contract37() As String
    Contract37 = "ok"
    Dim c As New TContract37_C
End Function
'== TContract37_C class
Implements TContract37_I
Private Static Sub TContract37_I_A(): End Sub
'== TContract37_I class
Sub A(): End Sub
'== TContract38
Option Explicit
Public Function Contract38() As String
    Contract38 = "ok"
    Dim c As New TContract38_C
End Function
'== TContract38_C class
Implements TContract38_I
Friend Sub TContract38_I_A(): End Sub
'== TContract38_I class
Sub A(): End Sub
'== THears1
Option Explicit
Public Function Hears1() As String
    Hears1 = "ok"
    Dim c As New THears1_C
End Function
'== THears1_C class
Private WithEvents x As THears1_D
Private Sub x_E(a As Collection): End Sub
'== THears1_D class
Event E(a As Object)
'== THears2
Option Explicit
Public Function Hears2() As String
    Hears2 = "ok"
    Dim c As New THears2_C
End Function
'== THears2_C class
Private WithEvents x As THears2_D
Private Sub x_E(a() As Long): End Sub
'== THears2_D class
Event E(a() As Long)
'== THears3
Option Explicit
Public Function Hears3() As String
    Hears3 = "ok"
    Dim c As New THears3_C
End Function
'== THears3_C class
Private WithEvents x As THears3_D
Public Sub x_E(): End Sub
'== THears3_D class
Event E()
'== THears4
Option Explicit
Public Function Hears4() As String
    Hears4 = "ok"
    Dim c As New THears4_C
End Function
'== THears4_C class
Private WithEvents x As THears4_D
Private Static Sub x_E(): End Sub
'== THears4_D class
Event E()
'== THears5
Option Explicit
Public Function Hears5() As String
    Hears5 = "ok"
    Dim c As New THears5_C
End Function
'== THears5_C class
Private WithEvents x As THears5_D
Private Sub x_E(Optional a): End Sub
'== THears5_D class
Event E(a)
'== THears6
Option Explicit
Public Function Hears6() As String
    Hears6 = "ok"
    Dim c As New THears6_C
End Function
'== THears6_C class
Private WithEvents x As THears6_D
Private Sub x_E(ParamArray a()): End Sub
'== THears6_D class
Event E(a() As Long)
'== THears7
Option Explicit
Public Function Hears7() As String
    Hears7 = "ok"
    Dim c As New THears7_C
End Function
'== THears7_C class
Private WithEvents x As THears7_D
Private x_E As Long
'== THears7_D class
Event E()
'== THears8
Option Explicit
Public Function Hears8() As String
    Hears8 = "ok"
    Dim c As New THears8_C
End Function
'== THears8_C class
Private WithEvents x As THears8_D
Private Sub x_E(b As Long): End Sub
'== THears8_D class
Public Enum N
a
End Enum
Event E(b As N)
'== TChain1
Option Explicit
Public Function Chain1() As String
    Chain1 = "ok"
    Dim c As TChain1_C
End Function
'== TChain1_C class
Private d As TChain1_D
'== TChain1_D class
Dim x As Nope
'== TChain2
Option Explicit
Public Function Chain2() As String
    Chain2 = "ok"
    Dim c As TChain2_C
End Function
'== TChain2_C class
Public d As TChain2_D
'== TChain2_D class
Dim x As Nope
'== TChain3
Option Explicit
Public Function Chain3() As String
    Chain3 = "ok"
    Dim c As TChain3_C
End Function
'== TChain3_C class
Sub F(): Dim d As TChain3_D: End Sub
'== TChain3_D class
Dim x As Nope
'== TChain4
Option Explicit
Public Function Chain4() As String
    Chain4 = "ok"
    Dim c As TChain4_C
End Function
'== TChain4_C class
Sub F(d As TChain4_D): End Sub
'== TChain4_D class
Dim x As Nope
'== TChain5
Option Explicit
Public Function Chain5() As String
    Chain5 = "ok"
    Dim c As TChain5_C
End Function
'== TChain5_C class
Private Sub F(d As TChain5_D): End Sub
'== TChain5_D class
Dim x As Nope
'== TChain6
Option Explicit
Public Function Chain6() As String
    Chain6 = "ok"
    Dim c As TChain6_C
End Function
'== TChain6_C class
Function F() As TChain6_D: End Function
'== TChain6_D class
Dim x As Nope
'== TChain7
Option Explicit
Public Function Chain7() As String
    Chain7 = "ok"
    Dim c As TChain7_C
End Function
'== TChain7_C class
Implements TChain7_D
'== TChain7_D class
Dim x As Nope
'== TChain8
Option Explicit
Private c As TChain8_D
Public Function Chain8() As String
    Chain8 = "ok"
End Function
'== TChain8_D class
Dim x As Nope
'== TChain9
Option Explicit
Private c As New TChain9_D
Public Function Chain9() As String
    Chain9 = "ok"
End Function
'== TChain9_D class
Dim x As Nope
'== TChain10
Option Explicit
Public Function Chain10() As String
    Chain10 = "ok"
End Function
Sub G(c As TChain10_D): End Sub
'== TChain10_D class
Dim x As Nope
'== TChain11
Option Explicit
Public Function Chain11() As String
    Chain11 = "ok"
End Function
Sub G(): Dim c As TChain11_D: End Sub
'== TChain11_D class
Dim x As Nope
'== TChain12
Option Explicit
Public Function Chain12() As String
    Chain12 = "ok"
End Function
Function G() As TChain12_D: End Function
'== TChain12_D class
Dim x As Nope
'== TChain13
Option Explicit
Private Type T
c As TChain13_D
End Type
Public Function Chain13() As String
    Chain13 = "ok"
End Function
'== TChain13_D class
Dim x As Nope
'== TChain14
Option Explicit
Public Function Chain14() As String
    Chain14 = "ok"
    Dim o As Object, x: x = 5: If x = 6 Then x = TypeOf o Is TChain14_D
End Function
'== TChain14_D class
Dim x As Nope
'== TChain15
Option Explicit
Public Function Chain15() As String
    Chain15 = "ok"
    Dim o As Object: If 0 Then Set o = New TChain15_D
End Function
'== TChain15_D class
Dim x As Nope
'== TChain16
Option Explicit
Public Function Chain16() As String
    Chain16 = "ok"
    Dim o As Object: Set o = New TChain16_D
End Function
'== TChain16_D class
Dim x As Nope
'== TChain17
Option Explicit
Public Function Chain17() As String
    Chain17 = "ok"
    F
End Function
'== TChain17_O
Private c As TChain17_D
Sub F(): End Sub
'== TChain17_D class
Dim x As Nope
'== TChain18
Option Explicit
Public Function Chain18() As String
    Chain18 = "ok"
    If 0 Then F
End Function
'== TChain18_O
Dim x As Nope
Sub F(): End Sub
'== TChain19
Option Explicit
Public Function Chain19() As String
    Chain19 = "ok"
    Dim x: x = V
End Function
'== TChain19_O
Public V As TChain19_D
'== TChain19_D class
Dim x As Nope
'== TChain20
Option Explicit
Public Function Chain20() As String
    Chain20 = "ok"
    Dim x: x = K
End Function
'== TChain20_O
Public Const K = 5
Dim x As Nope
'== TChain21
Option Explicit
Public Function Chain21() As String
    Chain21 = "ok"
    Dim x: x = a
End Function
'== TChain21_O
Public Enum E
a
End Enum
Dim x As Nope
'== TChain22
Option Explicit
Public Function Chain22() As String
    Chain22 = "ok"
    Dim x As E
End Function
'== TChain22_O
Public Enum E
a
End Enum
Dim x As Nope
'== TChain23
Option Explicit
Public Function Chain23() As String
    Chain23 = "ok"
    Dim x As T
End Function
'== TChain23_O
Public Type T
a As Long
End Type
Dim x As Nope
'== TChain24
Option Explicit
Public Function Chain24() As String
    Chain24 = "ok"
    Dim x: x = V
End Function
'== TChain24_O
Public V
Dim x
Dim x
'== TChain25
Option Explicit
Public Function Chain25() As String
    Chain25 = "ok"
    Dim x: x = V
End Function
'== TChain25_O
Public V
x =
'== TChain26
Option Explicit
Public Function Chain26() As String
    Chain26 = "ok"
    Dim x: x = V
End Function
'== TChain26_O
Public V
Sub F(a As Nope): End Sub
'== TChain27
Option Explicit
Public Function Chain27() As String
    Chain27 = "ok"
    Dim c As New TChain27_C
End Function
'== TChain27_C class
Sub F()
x =
End Sub
'== TChain28
Option Explicit
Public Function Chain28() As String
    Chain28 = "ok"
    Dim c As New TChain28_C: Dim x: x = c Is Nothing
End Function
'== TChain28_C class
Sub F()
x =
End Sub
'== TChain29
Option Explicit
Public Function Chain29() As String
    Chain29 = "ok"
    Dim c As TChain29_C
End Function
'== TChain29_C class
Sub F()
Do
End Sub
'== TChain30
Option Explicit
Public Function Chain30() As String
    Chain30 = "ok"
    Dim c As TChain30_C
End Function
'== TChain30_C class
Sub F()

'== TChain31
Option Explicit
Public Function Chain31() As String
    Chain31 = "ok"
    Dim c As New TChain31_C: c.v = 5
End Function
'== TChain31_C class
Public v
Sub F()
x =
End Sub
'== TChain32
Option Explicit
Public Function Chain32() As String
    Chain32 = "ok"
    Dim c As New TChain32_C: c.G
End Function
'== TChain32_C class
Sub G(): End Sub
Sub F()
x =
End Sub
'== TChain33
Option Explicit
Public Function Chain33() As String
    Chain33 = "ok"
    Dim c As New TChain33_C: c.G
End Function
'== TChain33_C class
Sub G(): End Sub
Sub F()
Dim a As Nope
End Sub
'== TChain34
Option Explicit
Public Function Chain34() As String
    Chain34 = "ok"
    x = : Dim c As TChain34_D
End Function
'== TChain34_D class
Dim x As Nope
'== TChain35
Option Explicit
Public Function Chain35() As String
    Chain35 = "ok"
    y = 5: Dim c As TChain35_D
End Function
'== TChain35_D class
Dim x As Nope
'== TChain36
Option Explicit
Public Function Chain36() As String
    Chain36 = "ok"
    Dim c As TChain36_D: x =
End Function
'== TChain36_D class
Dim x As Nope
'== TChain37
Option Explicit
Public Function Chain37() As String
    Chain37 = "ok"
    Dim x: x = c.a: Dim c As TChain37_D
End Function
'== TChain37_D class
Dim x As Nope
'== TBefore1
Option Explicit
Const A = B
Const B = 5
Public Function Before1() As String
    Before1 = "ok"
End Function
'== TBefore2
Option Explicit
Const A = TBefore2_O.K
Public Function Before2() As String
    Before2 = "ok"
End Function
'== TBefore2_O
Public Const K = 5
'== TBefore3
Option Explicit
Const A = K
Public Function Before3() As String
    Before3 = "ok"
End Function
'== TBefore3_O
Public Const K = 5
'== TBefore4
Option Explicit
Enum E
a = B
End Enum
Const B = 5
Public Function Before4() As String
    Before4 = "ok"
End Function
'== TBefore5
Option Explicit
Dim a(B)
Const B = 5
Public Function Before5() As String
    Before5 = "ok"
End Function
'== TBefore6
Option Explicit
Type T
s As String * N
End Type
Const N = 5
Public Function Before6() As String
    Before6 = "ok"
End Function
'== TBefore7
Option Explicit
Type T
a(N) As Long
End Type
Const N = 5
Public Function Before7() As String
    Before7 = "ok"
End Function
'== TBefore8
Option Explicit
Enum E
a = b
b = 5
End Enum
Public Function Before8() As String
    Before8 = "ok"
End Function
'== TBefore9
Option Explicit
Enum E
a = 5
b = a
End Enum
Public Function Before9() As String
    Before9 = "ok"
End Function
'== TBefore10
Option Explicit
Enum E
a = F.x
End Enum
Enum F
x
End Enum
Public Function Before10() As String
    Before10 = "ok"
End Function
'== TBefore11
Option Explicit
Enum E
a = x
End Enum
Enum F
x
End Enum
Public Function Before11() As String
    Before11 = "ok"
End Function
'== TBefore12
Option Explicit
Enum E
a = E.b
b = 5
End Enum
Public Function Before12() As String
    Before12 = "ok"
End Function
'== TBefore13
Option Explicit
Public Function Before13() As String
    Before13 = "ok"
    Dim a(c): Const c = 5
End Function
'== TBefore14
Option Explicit
Public Function Before14() As String
    Before14 = "ok"
    Dim s As String * c: Const c = 5
End Function
'== TBefore15
Option Explicit
Public Function Before15() As String
    Before15 = "ok"
    Const a = b: Const b = 5
End Function
'== TBefore16
Option Explicit
Public Function Before16() As String
    Before16 = "ok"
    Dim x: x = c: Const c = 5
End Function
'== TBefore17
Option Explicit
Public Function Before17() As String
    Before17 = "ok"
    c = 5: Dim c
End Function
'== TBefore18
Option Explicit
Public Function Before18() As String
    Before18 = "ok"
    Dim x: x = UBound(a): Dim a(5)
End Function
'== TBefore19
Option Explicit
Public Const A = B
Public Function Before19() As String
    Before19 = "ok"
End Function
'== TBefore19_O
Public Const B = A
'== TBefore20
Option Explicit
Dim x As E
Enum E
a
End Enum
Public Function Before20() As String
    Before20 = "ok"
End Function
'== TBefore21
Option Explicit
Dim x As T
Type T
a As Long
End Type
Public Function Before21() As String
    Before21 = "ok"
End Function
'== TBefore22
Option Explicit
Dim x(E.a)
Enum E
a
End Enum
Public Function Before22() As String
    Before22 = "ok"
End Function
'== TBefore23
Option Explicit
Public Function Before23() As String
    Before23 = "ok"
    Dim x: x = Z
End Function
'== TBefore23_O
Public Const Z = Y
'== TBefore23_N
Public Const Y = 5
'== TNamed1
Option Explicit
Public Function Named1() As String
    Named1 = "ok"
    Dim [ab]
End Function
'== TNamed2
Option Explicit
Public Function Named2() As String
    Named2 = "ok"
    Dim [If]
End Function
'== TNamed3
Option Explicit
Public Function Named3() As String
    Named3 = "ok"
    Dim [_a]
End Function
'== TNamed4
Option Explicit
Public Function Named4() As String
    Named4 = "ok"
    Const [x y] = 5
End Function
'== TNamed5
Option Explicit
Public Function Named5() As String
    Named5 = "ok"
End Function
Sub [a b](): End Sub
'== TNamed6
Option Explicit
Public Function Named6() As String
    Named6 = "ok"
End Function
Sub [ab](): End Sub
'== TNamed7
Option Explicit
Public Function Named7() As String
    Named7 = "ok"
    Dim x As [Collection]
End Function
'== TNamed8
Option Explicit
Public Function Named8() As String
    Named8 = "ok"
    Dim x As [Nope]
End Function
'== TNamed9
Option Explicit
Public Function Named9() As String
    Named9 = "ok"
    Dim ab: [ab] = 5
End Function
'== TNamed10
Option Explicit
Public Function Named10() As String
    Named10 = "ok"
    Dim ab: ab = 5: Dim x: x = [ab]: If x <> 5 Then x = Nope()
End Function
'== TNamed11
Option Explicit
Enum E
[If] = 1
End Enum
Public Function Named11() As String
    Named11 = "ok"
    Dim x: x = [If]: x = E.[If]
End Function
'== TNamed12
Option Explicit
Type T
[a b] As Long
End Type
Public Function Named12() As String
    Named12 = "ok"
    Dim t As T: t.[a b] = 5
End Function
'== TNamed13
Option Explicit
Type T
[If] As Long
End Type
Public Function Named13() As String
    Named13 = "ok"
End Function
'== TNamed14
Option Explicit
Enum E
[a b]
End Enum
Public Function Named14() As String
    Named14 = "ok"
End Function
'== TNamed15
Option Explicit
Enum E
[_ab]
End Enum
Public Function Named15() As String
    Named15 = "ok"
End Function
'== TNamed16
Option Explicit
Dim [a b]
Public Function Named16() As String
    Named16 = "ok"
End Function
'== TNamed17
Option Explicit
Dim [ab]
Public Function Named17() As String
    Named17 = "ok"
End Function
'== TNamed18
Option Explicit
Const [ab] = 1
Public Function Named18() As String
    Named18 = "ok"
End Function
'== TNamed19
Option Explicit
Public Function Named19() As String
    Named19 = "ok"
    Dim x: If 0 Then x = [a1]
End Function
'== TNamed20
Option Explicit
Public Function Named20() As String
    Named20 = "ok"
    Dim x: If 0 Then x = [a1:b2].Value
End Function
'== TNamed21
Option Explicit
Public Function Named21() As String
    Named21 = "ok"
    If 0 Then [a1] = 5
End Function
'== TNamed22
Option Explicit
Public Function Named22() As String
    Named22 = "ok"
    Dim x: If 0 Then x = [Sheet1!a1]
End Function
'== TNamed23
Option Explicit
DefInt A
DefInt A
Public Function Named23() As String
    Named23 = "ok"
End Function
'== TNamed24
Option Explicit
DefInt A-B
DefLng B-C
Public Function Named24() As String
    Named24 = "ok"
End Function
'== TNamed25
Option Explicit
Dim a, A
Public Function Named25() As String
    Named25 = "ok"
End Function
'== TNamed26
Option Explicit
Public Function Named26() As String
    Named26 = "ok"
    [a]: GoTo a
End Function
'== TNamed27
Option Explicit
Public Function Named27() As String
    Named27 = "ok"
    Dim x: x = [ab
End Function
'== TSign1
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign1() As String
    Sign1 = "ok"
    Dim x: x = FreeFile%
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign2
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign2() As String
    Sign2 = "ok"
    Dim x: x = FreeFile&
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign3
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign3() As String
    Sign3 = "ok"
    Dim x: x = Timer!
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign4
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign4() As String
    Sign4 = "ok"
    Dim x: x = Timer#
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign5
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign5() As String
    Sign5 = "ok"
    Dim x: x = Time$
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign6
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign6() As String
    Sign6 = "ok"
    Dim x: x = Date$
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign7
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign7() As String
    Sign7 = "ok"
    Dim x: x = Now#
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign8
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign8() As String
    Sign8 = "ok"
    Dim x: x = Now$
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign9
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign9() As String
    Sign9 = "ok"
    Dim x: x = Left%("a", 1)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign10
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign10() As String
    Sign10 = "ok"
    Dim x: x = Left$("a", 1)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign11
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign11() As String
    Sign11 = "ok"
    Dim x: x = Len&("a")
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign12
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign12() As String
    Sign12 = "ok"
    Dim x: x = CInt%(5)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign13
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign13() As String
    Sign13 = "ok"
    Dim x: x = CStr$(5)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign14
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign14() As String
    Sign14 = "ok"
    Dim x: x = EOF%(1)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign15
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign15() As String
    Sign15 = "ok"
    Dim x: x = Rnd!
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign16
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign16() As String
    Sign16 = "ok"
    Dim x: x = Rnd#
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign17
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign17() As String
    Sign17 = "ok"
    Dim x: x = Abs#(5)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign18
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign18() As String
    Sign18 = "ok"
    Dim x: x = Array$(1)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign19
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign19() As String
    Sign19 = "ok"
    Dim x: x = One&
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign20
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign20() As String
    Sign20 = "ok"
    Dim x: x = One%
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign21
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign21() As String
    Sign21 = "ok"
    Dim x: x = Txt$
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign22
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign22() As String
    Sign22 = "ok"
    Dim x: x = Txt%
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign23
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign23() As String
    Sign23 = "ok"
    Dim x: x = Vnt$
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign24
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign24() As String
    Sign24 = "ok"
    Dim x: x = Obj1$
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign25
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign25() As String
    Sign25 = "ok"
    Dim c As String, x: x = c$
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign26
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign26() As String
    Sign26 = "ok"
    Dim c As String, x: x = c%
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign27
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign27() As String
    Sign27 = "ok"
    Dim x: x = vbCr$
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign28
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign28() As String
    Sign28 = "ok"
    Dim x: x = vbYes&
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign29
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign29() As String
    Sign29 = "ok"
    Dim x: x = vbYes%
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign30
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign30() As String
    Sign30 = "ok"
    Dim n As Long, x: x = n&
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign31
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign31() As String
    Sign31 = "ok"
    Dim n As Long: n& = 5
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign32
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign32() As String
    Sign32 = "ok"
    Dim n As Long: n% = 5
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign33
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign33() As String
    Sign33 = "ok"
    Dim n: n% = 5
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign34
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign34() As String
    Sign34 = "ok"
    Dim n: n$ = "a"
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign35
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign35() As String
    Sign35 = "ok"
    Dim n%: n = 5: n% = 6
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign36
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign36() As String
    Sign36 = "ok"
    Dim n%, n$
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign37
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign37() As String
    Sign37 = "ok"
    Dim r As Rec: r.a& = 5
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign38
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign38() As String
    Sign38 = "ok"
    Dim r As Rec: r.a% = 5
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign39
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign39() As String
    Sign39 = "ok"
    Dim c As New Collection, x: x = c.Count&
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign40
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign40() As String
    Sign40 = "ok"
    Dim c As New Collection, x: x = c.Count%
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign41
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign41() As String
    Sign41 = "ok"
    Dim x: x = Mid$("abc", 1)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign42
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign42() As String
    Sign42 = "ok"
    Dim x: x = InStr&("a", "a")
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign43
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign43() As String
    Sign43 = "ok"
    Dim x: x = Chr%(5)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign44
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign44() As String
    Sign44 = "ok"
    Dim x: x = Err.Number&
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign45
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign45() As String
    Sign45 = "ok"
    Dim x: x = Err.Number%
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign46
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign46() As String
    Sign46 = "ok"
    Dim x: x = Err.Description$
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign47
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign47() As String
    Sign47 = "ok"
    Beep%
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign48
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign48() As String
    Sign48 = "ok"
    MsgBox%
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign49
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign49() As String
    Sign49 = "ok"
    Dim a%(5): a%(1) = 5
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign50
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign50() As String
    Sign50 = "ok"
    Dim a(5) As Long: a&(1) = 5
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign51
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign51() As String
    Sign51 = "ok"
    Dim a(5) As Long: a%(1) = 5
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign52
Option Explicit
Public Function Sign52() As String
    Sign52 = "ok"
End Function
Sub F%(): End Sub
'== TSign53
Option Explicit
Public Function Sign53() As String
    Sign53 = "ok"
End Function
Property Get P%(): End Property
'== TSign54
Option Explicit
Public Function Sign54() As String
    Sign54 = "ok"
End Function
Property Let P%(v): End Property
'== TSign55
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign55() As String
    Sign55 = "ok"
    Const c% = 5: Dim x: x = c%
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign56
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign56() As String
    Sign56 = "ok"
    Const c = 5: Dim x: x = c%
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign57
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign57() As String
    Sign57 = "ok"
    Const c = 5: Dim x: x = c&
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign58
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign58() As String
    Sign58 = "ok"
    Dim x: x = CDate$(5)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign59
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign59() As String
    Sign59 = "ok"
    Dim x: x = Hex$(5)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign60
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign60() As String
    Sign60 = "ok"
    Dim x: x = Hex%(5)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign61
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign61() As String
    Sign61 = "ok"
    Dim x: x = IIf%(1, 2, 3)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TSign62
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Sign62() As String
    Sign62 = "ok"
    Dim x: x = LBound&(Array(1))
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove1
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move1() As String
    Move1 = "ok"
    Dim r As Rec, q As Rec: LSet r = q
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove2
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move2() As String
    Move2 = "ok"
    Dim r As Txt5, q As Txt5: LSet r = q
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove3
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move3() As String
    Move3 = "ok"
    Dim r As Txt5, q As Other: LSet r = q
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove4
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move4() As String
    Move4 = "ok"
    Dim r As Other, q As Txt5: LSet r = q
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove5
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move5() As String
    Move5 = "ok"
    Dim r As Any1, q As Any1: LSet r = q
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove6
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move6() As String
    Move6 = "ok"
    Dim r As Any1, q As Other: LSet r = q
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove7
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move7() As String
    Move7 = "ok"
    Dim r As Other, q As Any1: LSet r = q
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove8
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move8() As String
    Move8 = "ok"
    Dim r As Hold, q As Other: LSet r = q
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove9
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move9() As String
    Move9 = "ok"
    Dim r As Hold, q As Hold: LSet r = q
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove10
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move10() As String
    Move10 = "ok"
    Dim r As Deep, q As Other: LSet r = q
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove11
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move11() As String
    Move11 = "ok"
    Dim r As Dyn, q As Other: LSet r = q
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove12
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move12() As String
    Move12 = "ok"
    Dim r As Fix3, q As Other: LSet r = q
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove13
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move13() As String
    Move13 = "ok"
    Dim r As Other, q As Rec: LSet r = q
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove14
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move14() As String
    Move14 = "ok"
    Dim r As Rec: Get #1, , r.a
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove15
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move15() As String
    Move15 = "ok"
    Dim r As Rec: Get #1, , r.s
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove16
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move16() As String
    Move16 = "ok"
    Dim a(2) As Long: Get #1, , a(1)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove17
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move17() As String
    Move17 = "ok"
    Get #1, , One
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove18
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move18() As String
    Move18 = "ok"
    Put #1, , One
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove19
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move19() As String
    Move19 = "ok"
    Put #1, , 5
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove20
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move20() As String
    Move20 = "ok"
    Get #1, , Nope
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove21
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move21() As String
    Move21 = "ok"
    Dim h As Hold: Put #1, , h
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove22
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move22() As String
    Move22 = "ok"
    Dim h As Hold: Get #1, , h
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove23
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move23() As String
    Move23 = "ok"
    Put #1, , Nothing
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove24
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move24() As String
    Move24 = "ok"
    Dim h As Any1: Put #1, , h
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove25
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move25() As String
    Move25 = "ok"
    Dim v: Get #1, , v
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove26
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move26() As String
    Move26 = "ok"
    Dim a(2) As Collection: Put #1, , a
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove27
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move27() As String
    Move27 = "ok"
    Dim o As Object: Put #1, , o
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove28
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move28() As String
    Move28 = "ok"
    Dim h(2) As Hold: Put #1, , h
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove29
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move29() As String
    Move29 = "ok"
    Dim v: Put #1, , v.x
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove30
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move30() As String
    Move30 = "ok"
    Get #1, , Vnt
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove31
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move31() As String
    Move31 = "ok"
    Get #1, , Me
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove32
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move32() As String
    Move32 = "ok"
    Dim c As New Collection: Get #1, , c.Count
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove33
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move33() As String
    Move33 = "ok"
    Dim c As New Collection: Put #1, , c.Count
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove34
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move34() As String
    Move34 = "ok"
    Input #1, One
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove35
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move35() As String
    Move35 = "ok"
    Input #1, Vnt
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove36
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move36() As String
    Move36 = "ok"
    Input #1, One, 5
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove37
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move37() As String
    Move37 = "ok"
    Dim n: Input #1, n + 1
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove38
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move38() As String
    Move38 = "ok"
    Dim n: Input #1, (n)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove39
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move39() As String
    Move39 = "ok"
    Input #1, "a"
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove40
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move40() As String
    Move40 = "ok"
    Input #1, vbCr
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove41
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move41() As String
    Move41 = "ok"
    Dim o As Object: Input #1, o
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove42
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move42() As String
    Move42 = "ok"
    Dim v: Input #1, v.x
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove43
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move43() As String
    Move43 = "ok"
    Dim r As Rec: Input #1, r.a
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove44
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move44() As String
    Move44 = "ok"
    Dim r As Rec: Input #1, r.list
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove45
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move45() As String
    Move45 = "ok"
    Dim c As New Collection: Input #1, c.Count
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove46
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move46() As String
    Move46 = "ok"
    Line Input #1, 5
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove47
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move47() As String
    Move47 = "ok"
    Line Input #1, "a"
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove48
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move48() As String
    Move48 = "ok"
    Line Input #1, One
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove49
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move49() As String
    Move49 = "ok"
    Line Input #1, Txt
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove50
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move50() As String
    Move50 = "ok"
    Dim r As Rec: Line Input #1, r.s
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove51
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move51() As String
    Move51 = "ok"
    Const c = 5: Line Input #1, c
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove52
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move52() As String
    Move52 = "ok"
    Dim r As Rec: Line Input #1, r
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove53
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move53() As String
    Move53 = "ok"
    Dim c As New Collection: Line Input #1, c
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove54
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move54() As String
    Move54 = "ok"
    Dim a(2): Line Input #1, a
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove55
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move55() As String
    Move55 = "ok"
    Dim a(2) As String: Line Input #1, a(1)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove56
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move56() As String
    Move56 = "ok"
    Line Input #1, vbCr
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove57
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move57() As String
    Move57 = "ok"
    Dim v: Line Input #1, v.x
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove58
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move58() As String
    Move58 = "ok"
    Dim d As Date: Line Input #1, d
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove59
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move59() As String
    Move59 = "ok"
    Dim o As Object: Line Input #1, o
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove60
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move60() As String
    Move60 = "ok"
    Dim x: x = LOF(#1)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove61
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move61() As String
    Move61 = "ok"
    Dim x: x = Loc(#1)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove62
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move62() As String
    Move62 = "ok"
    Dim x: x = Seek(#1)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove63
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move63() As String
    Move63 = "ok"
    Dim x: x = FreeFile(#1)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove64
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move64() As String
    Move64 = "ok"
    Close (#1)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove65
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move65() As String
    Move65 = "ok"
    Close #1, 2
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove66
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move66() As String
    Move66 = "ok"
    Dim x: x = Input(1, #1, 2)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove67
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move67() As String
    Move67 = "ok"
    Dim x: x = InputB(1, #1)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove68
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move68() As String
    Move68 = "ok"
    Dim x: x = FileAttr(#1, 1)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove69
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move69() As String
    Move69 = "ok"
    Print #"a", 5
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove70
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move70() As String
    Move70 = "ok"
    Dim o As Object: Print #o, 5
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove71
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move71() As String
    Move71 = "ok"
    Open 5 For Input As #1
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove72
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move72() As String
    Move72 = "ok"
    Open "x" For Input As "a"
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove73
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move73() As String
    Move73 = "ok"
    Dim r As Rec: Write #1, r
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove74
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move74() As String
    Move74 = "ok"
    Dim a(2): Print #1, a
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove75
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move75() As String
    Move75 = "ok"
    Dim a(2): Write #1, a(1)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove76
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move76() As String
    Move76 = "ok"
    Dim r As Rec: Open r For Input As #1
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove77
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move77() As String
    Move77 = "ok"
    Dim r As Rec: Close r
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove78
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move78() As String
    Move78 = "ok"
    Dim r As Rec: Seek #1, r
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove79
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move79() As String
    Move79 = "ok"
    Dim r As Rec: Print #1, Tab(r)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove80
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move80() As String
    Move80 = "ok"
    Print #1, Tab
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove81
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move81() As String
    Move81 = "ok"
    Print #1, Tab()
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove82
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move82() As String
    Move82 = "ok"
    Print #1, Spc
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove83
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move83() As String
    Move83 = "ok"
    Print #1, Spc(5); Tab(5); 5
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove84
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move84() As String
    Move84 = "ok"
    Dim x: x = Tab(5)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove85
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move85() As String
    Move85 = "ok"
    Debug.Print Tab(5); 5; Spc(3)
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove86
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move86() As String
    Move86 = "ok"
    Debug.Write 5
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove87
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move87() As String
    Move87 = "ok"
    Debug.Print
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove88
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move88() As String
    Move88 = "ok"
    Debug.Assert
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove89
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move89() As String
    Move89 = "ok"
    Debug.Assert 1, 2
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove90
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move90() As String
    Move90 = "ok"
    Debug
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove91
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move91() As String
    Move91 = "ok"
    Dim x: x = Debug
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TMove92
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Private Type Hold
    c As Collection
End Type
Private Type Any1
    v As Variant
End Type
Private Type Txt5
    s As String * 5
    n As Long
End Type
Private Type Deep
    t As Txt5
End Type
Private Type Dyn
    a() As Long
End Type
Private Type Fix3
    a(3) As Long
End Type
Public Function Move92() As String
    Move92 = "ok"
    Dim x: Set x = Debug
End Function
Function One() As Long: End Function
Function Txt() As String: End Function
Function Vnt(): End Function
Function Obj1() As Object: End Function
'== TDeep1
Option Explicit
Public Function Deep1() As String
    Deep1 = "ok"
    Dim x: x = ((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((1))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))
End Function
'== TDeep2
Option Explicit
Public Function Deep2() As String
    Deep2 = "ok"
    Dim x: x = ((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((1))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))
End Function
'== TDeep3
Option Explicit
Public Function Deep3() As String
    Deep3 = "ok"
    Dim x: x = ((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((1))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))
End Function
'== TDeep4
Option Explicit
Public Function Deep4() As String
    Deep4 = "ok"
    Dim x: x = ((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((((1))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))
End Function
'== TDeep5
Option Explicit
Public Function Deep5() As String
    Deep5 = "ok"
    Dim x: If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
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
'== TDeep6
Option Explicit
Public Function Deep6() As String
    Deep6 = "ok"
    Dim x: If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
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
'== TDeep7
Option Explicit
Public Function Deep7() As String
    Deep7 = "ok"
    Dim x: If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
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
'== TDeep8
Option Explicit
Public Function Deep8() As String
    Deep8 = "ok"
    Dim x: If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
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
'== TDeep9
Option Explicit
Public Function Deep9() As String
    Deep9 = "ok"
    Dim x: If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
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
'== TDeep10
Option Explicit
Public Function Deep10() As String
    Deep10 = "ok"
    Dim x: If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    If 1 Then
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
    End If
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
'== TDeep11
Option Explicit
Public Function Deep11() As String
    Deep11 = "ok"
    Dim x: x = 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1
End Function
'== TDeep12
Option Explicit
Public Function Deep12() As String
    Deep12 = "ok"
    Dim x: x = 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1 + 1
End Function
'== TDeep13
Option Explicit
Public Function Deep13() As String
    Deep13 = "ok"
    Dim x: x = Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not 1
End Function
'== TDeep14
Option Explicit
Public Function Deep14() As String
    Deep14 = "ok"
    Dim x: x = Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not Not 1
End Function
'== TDeep15
Option Explicit
Public Function Deep15() As String
    Deep15 = "ok"
    Dim x: x = ----------------------------------------------------------------------------------------------------1
End Function
'== TDeep16
Option Explicit
Public Function Deep16() As String
    Deep16 = "ok"
    Dim x: x = --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------1
End Function
'== TDeep17
Option Explicit
Public Function Deep17() As String
    Deep17 = "ok"
    Dim x: x = Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(1))))))))))))))))))))))))))))))))))))))))))))))))))
End Function
'== TDeep18
Option Explicit
Public Function Deep18() As String
    Deep18 = "ok"
    Dim x: x = Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(1))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))
End Function
'== TDeep19
Option Explicit
Public Function Deep19() As String
    Deep19 = "ok"
    Dim x: x = Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(Abs(1))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))))
End Function
'== TDeep20
Option Explicit
Public Function Deep20() As String
    Deep20 = "ok"
    Dim a0(0), a1(1), a2(2), a3(3), a4(4), a5(5), a6(6), a7(7), a8(8), a9(9), a10(10), a11(11), a12(12), a13(13), a14(14), a15(15), a16(16), a17(17), a18(18), a19(19), a20(20), a21(21), a22(22), a23(23), a24(24), a25(25), a26(26), a27(27), a28(28), a29(29), a30(30), a31(31), a32(32), a33(33), a34(34), a35(35), a36(36), a37(37), a38(38), a39(39), a40(40), a41(41), a42(42), a43(43), a44(44), a45(45), a46(46), a47(47), a48(48), a49(49), a50(50), a51(51), a52(52), a53(53), a54(54), a55(55), a56(56), a57(57), a58(58), a59(59)
End Function
'== TDeep21
Option Explicit
Public Function Deep21() As String
    Deep21 = "ok"
    Dim a(1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1) As Byte
End Function
'== TDeep22
Option Explicit
Public Function Deep22() As String
    Deep22 = "ok"
    Dim a(0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0) As Byte
End Function
'== TDeep23
Option Explicit
Public Function Deep23() As String
    Deep23 = "ok"
    Dim a(0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0) As Byte
End Function
'== TDeep24
Option Explicit
Public Function Deep24() As String
    Deep24 = "ok"
End Function
Sub F(a0, a1, a2, a3, a4, a5, a6, a7, a8, a9, a10, a11, a12, a13, a14, a15, a16, a17, a18, a19, a20, a21, a22, a23, a24, a25, a26, a27, a28, a29, a30, a31, a32, a33, a34, a35, a36, a37, a38, a39, a40, a41, a42, a43, a44, a45, a46, a47, a48, a49, a50, a51, a52, a53, a54, a55, a56, a57, a58, a59): End Sub
'== TDeep25
Option Explicit
Public Function Deep25() As String
    Deep25 = "ok"
End Function
Sub F(a0, a1, a2, a3, a4, a5, a6, a7, a8, a9, a10, a11, a12, a13, a14, a15, a16, a17, a18, a19, a20, a21, a22, a23, a24, a25, a26, a27, a28, a29, a30, a31, a32, a33, a34, a35, a36, a37, a38, a39, a40, a41, a42, a43, a44, a45, a46, a47, a48, a49, a50, a51, a52, a53, a54, a55, a56, a57, a58, a59, a60): End Sub
