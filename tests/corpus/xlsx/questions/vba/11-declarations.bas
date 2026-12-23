' Compiled one by one: every module is a program of its own, with those whose names begin with its name and "_".
' What does not compile answers with the words of Excel's message; what does, with "ok".
'== TDeclare1
Option Explicit
Const C = Nope
Public Function Declare1() As String
    Declare1 = "ok"
End Function
'== TDeclare2
Option Explicit
Const C = Len("ab")
Public Function Declare2() As String
    Declare2 = "ok"
End Function
'== TDeclare3
Option Explicit
Const C = Chr(65)
Public Function Declare3() As String
    Declare3 = "ok"
End Function
'== TDeclare4
Option Explicit
Const C As Integer = 40000
Public Function Declare4() As String
    Declare4 = "ok"
End Function
'== TDeclare5
Option Explicit
Const C As Integer = "x"
Public Function Declare5() As String
    Declare5 = "ok"
End Function
'== TDeclare6
Option Explicit
Const C As Integer = "5"
Public Function Declare6() As String
    Declare6 = "ok"
End Function
'== TDeclare7
Option Explicit
Const A = B
Const B = A
Public Function Declare7() As String
    Declare7 = "ok"
End Function
'== TDeclare8
Option Explicit
Const C As Object = Nothing
Public Function Declare8() As String
    Declare8 = "ok"
End Function
'== TDeclare9
Option Explicit
Const C As Collection = 5
Public Function Declare9() As String
    Declare9 = "ok"
End Function
'== TDeclare10
Option Explicit
Const C
Public Function Declare10() As String
    Declare10 = "ok"
End Function
'== TDeclare11
Option Explicit
Const C As Long
Public Function Declare11() As String
    Declare11 = "ok"
End Function
'== TDeclare12
Option Explicit
Const C = 1 / 0
Public Function Declare12() As String
    Declare12 = "ok"
End Function
'== TDeclare13
Option Explicit
Const C = "a" + 1
Public Function Declare13() As String
    Declare13 = "ok"
End Function
'== TDeclare14
Option Explicit
Const C = Nothing
Public Function Declare14() As String
    Declare14 = "ok"
End Function
'== TDeclare15
Option Explicit
Const C = Null
Public Function Declare15() As String
    Declare15 = "ok"
End Function
'== TDeclare16
Option Explicit
Const C = Empty
Public Function Declare16() As String
    Declare16 = "ok"
End Function
'== TDeclare17
Option Explicit
Const C = (1 + 2) * 3 Mod 4
Public Function Declare17() As String
    Declare17 = "ok"
End Function
'== TDeclare18
Option Explicit
Const C = 1 Like 2
Public Function Declare18() As String
    Declare18 = "ok"
End Function
'== TDeclare19
Option Explicit
Const C = Not 5
Public Function Declare19() As String
    Declare19 = "ok"
End Function
'== TDeclare20
Option Explicit
Const C = CInt(5)
Public Function Declare20() As String
    Declare20 = "ok"
End Function
'== TDeclare21
Option Explicit
Const C = Abs(-5)
Public Function Declare21() As String
    Declare21 = "ok"
End Function
'== TDeclare22
Option Explicit
Const C = vbYes + 1
Public Function Declare22() As String
    Declare22 = "ok"
End Function
'== TDeclare23
Option Explicit
Const C = VBA.vbYes
Public Function Declare23() As String
    Declare23 = "ok"
End Function
'== TDeclare24
Option Explicit
Const C = VbMsgBoxResult.vbYes
Public Function Declare24() As String
    Declare24 = "ok"
End Function
'== TDeclare25
Option Explicit
Const C = E.a
Enum E
a
End Enum
Public Function Declare25() As String
    Declare25 = "ok"
End Function
'== TDeclare26
Option Explicit
Const C = #1/2/2000#
Public Function Declare26() As String
    Declare26 = "ok"
End Function
'== TDeclare27
Option Explicit
Const C As Date = 5
Public Function Declare27() As String
    Declare27 = "ok"
End Function
'== TDeclare28
Option Explicit
Const C As String * 5 = "a"
Public Function Declare28() As String
    Declare28 = "ok"
End Function
'== TDeclare29
Option Explicit
Const C(3) = 5
Public Function Declare29() As String
    Declare29 = "ok"
End Function
'== TDeclare30
Option Explicit
Const C As Variant = 5
Public Function Declare30() As String
    Declare30 = "ok"
End Function
'== TDeclare31
Option Explicit
Const C% = 5
Public Function Declare31() As String
    Declare31 = "ok"
End Function
'== TDeclare32
Option Explicit
Const C% As Integer = 5
Public Function Declare32() As String
    Declare32 = "ok"
End Function
'== TDeclare33
Option Explicit
Const C$ = 5
Public Function Declare33() As String
    Declare33 = "ok"
End Function
'== TDeclare34
Option Explicit
Const C As Byte = -1
Public Function Declare34() As String
    Declare34 = "ok"
End Function
'== TDeclare35
Option Explicit
Const C = &H8000
Public Function Declare35() As String
    Declare35 = "ok"
End Function
'== TDeclare36
Option Explicit
Const C = -&H8000
Public Function Declare36() As String
    Declare36 = "ok"
End Function
'== TDeclare37
Option Explicit
Const C = 32767 + 1
Public Function Declare37() As String
    Declare37 = "ok"
End Function
'== TDeclare38
Option Explicit
Const C = "a" & 5
Public Function Declare38() As String
    Declare38 = "ok"
End Function
'== TDeclare39
Option Explicit
Const A = 1, B = 2, C = A + B
Public Function Declare39() As String
    Declare39 = "ok"
End Function
'== TDeclare40
Option Explicit
Const C = 5 Is Nothing
Public Function Declare40() As String
    Declare40 = "ok"
End Function
'== TDeclare41
Option Explicit
Enum E
End Enum
Public Function Declare41() As String
    Declare41 = "ok"
End Function
'== TDeclare42
Option Explicit
Enum E
A = "x"
End Enum
Public Function Declare42() As String
    Declare42 = "ok"
End Function
'== TDeclare43
Option Explicit
Enum E
A = 1.5
B = "5"
End Enum
Public Function Declare43() As String
    Declare43 = "ok"
End Function
'== TDeclare44
Option Explicit
Enum E
A = 3000000000#
End Enum
Public Function Declare44() As String
    Declare44 = "ok"
End Function
'== TDeclare45
Option Explicit
Enum E
A = 2147483647
B
End Enum
Public Function Declare45() As String
    Declare45 = "ok"
End Function
'== TDeclare46
Option Explicit
Enum E
A = Nope
End Enum
Public Function Declare46() As String
    Declare46 = "ok"
End Function
'== TDeclare47
Option Explicit
Enum E
A = B
B
End Enum
Public Function Declare47() As String
    Declare47 = "ok"
End Function
'== TDeclare48
Option Explicit
Enum E
A As Long
End Enum
Public Function Declare48() As String
    Declare48 = "ok"
End Function
'== TDeclare49
Option Explicit
Enum E: A: End Enum
Public Function Declare49() As String
    Declare49 = "ok"
End Function
'== TDeclare50
Option Explicit
Enum E
A, B
End Enum
Public Function Declare50() As String
    Declare50 = "ok"
End Function
'== TDeclare51
Option Explicit
Enum
A
End Enum
Public Function Declare51() As String
    Declare51 = "ok"
End Function
'== TDeclare52
Option Explicit
Enum E
A
Public Function Declare52() As String
    Declare52 = "ok"
End Function
'== TDeclare53
Option Explicit
Enum E
[_a b]
End Enum
Public Function Declare53() As String
    Declare53 = "ok"
End Function
'== TDeclare54
Option Explicit
Enum E
A(3)
End Enum
Public Function Declare54() As String
    Declare54 = "ok"
End Function
'== TDeclare55
Option Explicit
Enum E
A = -1
Private B
End Enum
Public Function Declare55() As String
    Declare55 = "ok"
End Function
'== TDeclare56
Option Explicit
Type T
End Type
Public Function Declare56() As String
    Declare56 = "ok"
End Function
'== TDeclare57
Option Explicit
Type T
x As T
End Type
Public Function Declare57() As String
    Declare57 = "ok"
End Function
'== TDeclare58
Option Explicit
Type T
x() As T
End Type
Public Function Declare58() As String
    Declare58 = "ok"
End Function
'== TDeclare59
Option Explicit
Type T
x As U
End Type
Type U
x As T
End Type
Public Function Declare59() As String
    Declare59 = "ok"
End Function
'== TDeclare60
Option Explicit
Type T
x As New Collection
End Type
Public Function Declare60() As String
    Declare60 = "ok"
End Function
'== TDeclare61
Option Explicit
Type T
x As U
End Type
Type U
y As Long
End Type
Public Function Declare61() As String
    Declare61 = "ok"
End Function
'== TDeclare62
Option Explicit
Type T
x
End Type
Public Function Declare62() As String
    Declare62 = "ok"
End Function
'== TDeclare63
Option Explicit
Type T
x As Long, y As Long
End Type
Public Function Declare63() As String
    Declare63 = "ok"
End Function
'== TDeclare64
Option Explicit
Type T
Dim x As Long
End Type
Public Function Declare64() As String
    Declare64 = "ok"
End Function
'== TDeclare65
Option Explicit
Type T
x As Nope
End Type
Public Function Declare65() As String
    Declare65 = "ok"
End Function
'== TDeclare66
Option Explicit
Type T
x As String * 0
End Type
Public Function Declare66() As String
    Declare66 = "ok"
End Function
'== TDeclare67
Option Explicit
Type T
x(n) As Long
End Type
Public Function Declare67() As String
    Declare67 = "ok"
End Function
'== TDeclare68
Option Explicit
Type T: x As Long: End Type
Public Function Declare68() As String
    Declare68 = "ok"
End Function
'== TDeclare69
Option Explicit
Type T
x As Long
Public Function Declare69() As String
    Declare69 = "ok"
End Function
'== TDeclare70
Option Explicit
Type
x As Long
End Type
Public Function Declare70() As String
    Declare70 = "ok"
End Function
'== TDeclare71
Option Explicit
Type T
x% As Long
End Type
Public Function Declare71() As String
    Declare71 = "ok"
End Function
'== TDeclare72
Option Explicit
Type T
x%
End Type
Public Function Declare72() As String
    Declare72 = "ok"
End Function
'== TDeclare73
Option Explicit
Type T
x As Long
x = 5
End Type
Public Function Declare73() As String
    Declare73 = "ok"
End Function
'== TDeclare74
Dim x
Option Explicit
Public Function Declare74() As String
    Declare74 = "ok"
End Function
'== TDeclare75
Option Explicit
Option Explicit
Public Function Declare75() As String
    Declare75 = "ok"
End Function
'== TDeclare76
Option Explicit
Option Nope
Public Function Declare76() As String
    Declare76 = "ok"
End Function
'== TDeclare77
Option Explicit
Option Base 2
Public Function Declare77() As String
    Declare77 = "ok"
End Function
'== TDeclare78
Option Explicit
Option Base 1
Option Base 0
Public Function Declare78() As String
    Declare78 = "ok"
End Function
'== TDeclare79
Option Explicit
Option Compare Nope
Public Function Declare79() As String
    Declare79 = "ok"
End Function
'== TDeclare80
Option Explicit
Option Compare Text
Option Compare Binary
Public Function Declare80() As String
    Declare80 = "ok"
End Function
'== TDeclare81
Option Explicit
Option Private Module
Public Function Declare81() As String
    Declare81 = "ok"
End Function
'== TDeclare82
Option Explicit
Dim x
Option Base 1
Public Function Declare82() As String
    Declare82 = "ok"
End Function
'== TDeclare83
Option Explicit
Option
Public Function Declare83() As String
    Declare83 = "ok"
End Function
'== TDeclare84
Option Explicit 5
Public Function Declare84() As String
    Declare84 = "ok"
End Function
'== TDeclare85
Option Explicit
x = 1
Public Function Declare85() As String
    Declare85 = "ok"
End Function
'== TDeclare86
Option Explicit
Debug.Print 1
Public Function Declare86() As String
    Declare86 = "ok"
End Function
'== TDeclare87
Option Explicit
MsgBox ""
Public Function Declare87() As String
    Declare87 = "ok"
End Function
'== TDeclare88
Option Explicit
If 1 Then
Public Function Declare88() As String
    Declare88 = "ok"
End Function
'== TDeclare89
Option Explicit
For
Public Function Declare89() As String
    Declare89 = "ok"
End Function
'== TDeclare90
Option Explicit
Static x
Public Function Declare90() As String
    Declare90 = "ok"
End Function
'== TDeclare91
Option Explicit
Global x
Public Function Declare91() As String
    Declare91 = "ok"
End Function
'== TDeclare92
Option Explicit
Global Const x = 1
Public Function Declare92() As String
    Declare92 = "ok"
End Function
'== TDeclare93
Option Explicit
Dim x As String * 0
Public Function Declare93() As String
    Declare93 = "ok"
End Function
'== TDeclare94
Option Explicit
Dim x As String * 65526
Public Function Declare94() As String
    Declare94 = "ok"
End Function
'== TDeclare95
Option Explicit
Dim x As String * 65527
Public Function Declare95() As String
    Declare95 = "ok"
End Function
'== TDeclare96
Option Explicit
Dim x As String * 70000
Public Function Declare96() As String
    Declare96 = "ok"
End Function
'== TDeclare97
Option Explicit
Dim x As String * n
Public Function Declare97() As String
    Declare97 = "ok"
End Function
'== TDeclare98
Option Explicit
Const n = 5
Dim x As String * n
Public Function Declare98() As String
    Declare98 = "ok"
End Function
'== TDeclare99
Option Explicit
Dim x As String * -1
Public Function Declare99() As String
    Declare99 = "ok"
End Function
'== TDeclare100
Option Explicit
Dim x As String * "5"
Public Function Declare100() As String
    Declare100 = "ok"
End Function
'== TDeclare101
Option Explicit
Dim x As String * (5)
Public Function Declare101() As String
    Declare101 = "ok"
End Function
'== TDeclare102
Option Explicit
Dim x As String * 5.5
Public Function Declare102() As String
    Declare102 = "ok"
End Function
'== TDeclare103
Option Explicit
Dim x
DefInt A-Z
Public Function Declare103() As String
    Declare103 = "ok"
End Function
'== TDeclare104
Option Explicit
DefInt A
DefLng A
Public Function Declare104() As String
    Declare104 = "ok"
End Function
'== TDeclare105
Option Explicit
DefInt A-C, B
Public Function Declare105() As String
    Declare105 = "ok"
End Function
'== TDeclare106
Option Explicit
DefInt Z-A
Public Function Declare106() As String
    Declare106 = "ok"
End Function
'== TDeclare107
Option Explicit
DefInt 5
Public Function Declare107() As String
    Declare107 = "ok"
End Function
'== TDeclare108
Option Explicit
DefNope A
Public Function Declare108() As String
    Declare108 = "ok"
End Function
'== TDeclare109
Option Explicit
DefInt A-Z
Dim x
Dim y As Long
Public Function Declare109() As String
    Declare109 = "ok"
End Function
'== TDeclare110
Option Explicit
Dim x As Integer * 5
Public Function Declare110() As String
    Declare110 = "ok"
End Function
'== TDeclare111
Option Explicit
Dim x% As Long
Public Function Declare111() As String
    Declare111 = "ok"
End Function
'== TDeclare112
Option Explicit
Dim x$ As String
Public Function Declare112() As String
    Declare112 = "ok"
End Function
'== TDeclare113
Option Explicit
Dim x% As Integer
Public Function Declare113() As String
    Declare113 = "ok"
End Function
'== TDeclare114
Option Explicit
Dim WithEvents x As Collection
Public Function Declare114() As String
    Declare114 = "ok"
End Function
'== TDeclare115
Option Explicit
Dim x As Long = 5
Public Function Declare115() As String
    Declare115 = "ok"
End Function
'== TDeclare116
Option Explicit
Dim a As Long()
Public Function Declare116() As String
    Declare116 = "ok"
End Function
'== TDeclare117
Option Explicit
Dim 5x
Public Function Declare117() As String
    Declare117 = "ok"
End Function
'== TDeclare118
Option Explicit
Dim x As
Public Function Declare118() As String
    Declare118 = "ok"
End Function
'== TDeclare119
Option Explicit
Dim
Public Function Declare119() As String
    Declare119 = "ok"
End Function
'== TDeclare120
Option Explicit
Dim x,
Public Function Declare120() As String
    Declare120 = "ok"
End Function
'== TDeclare121
Option Explicit
Dim x y
Public Function Declare121() As String
    Declare121 = "ok"
End Function
'== TDeclare122
Option Explicit
Dim x.y
Public Function Declare122() As String
    Declare122 = "ok"
End Function
'== TDeclare123
Option Explicit
Dim If As Long
Public Function Declare123() As String
    Declare123 = "ok"
End Function
'== TDeclare124
Option Explicit
Dim _x
Public Function Declare124() As String
    Declare124 = "ok"
End Function
'== TDeclare125
Option Explicit
Dim x!y
Public Function Declare125() As String
    Declare125 = "ok"
End Function
'== TDeclare126
Option Explicit
Dim x-y
Public Function Declare126() As String
    Declare126 = "ok"
End Function
'== TDeclare127
Option Explicit
Dim [a b]
Public Function Declare127() As String
    Declare127 = "ok"
End Function
'== TDeclare128
Option Explicit
Dim ä As Long
Public Function Declare128() As String
    Declare128 = "ok"
End Function
'== TDeclare129
Option Explicit
Dim x As [Long]
Public Function Declare129() As String
    Declare129 = "ok"
End Function
'== TDeclare130
Option Explicit
Public Dim x
Public Function Declare130() As String
    Declare130 = "ok"
End Function
'== TDeclare131
Option Explicit
Private Public x
Public Function Declare131() As String
    Declare131 = "ok"
End Function
'== TDeclare132
Option Explicit
Public
Public Function Declare132() As String
    Declare132 = "ok"
End Function
'== TDeclare133
Option Explicit
Private Declare Sub F
Public Function Declare133() As String
    Declare133 = "ok"
End Function
'== TDeclare134
Option Explicit
Dim New As Long
Public Function Declare134() As String
    Declare134 = "ok"
End Function
'== TDeclare135
Option Explicit
Dim Me As Long
Public Function Declare135() As String
    Declare135 = "ok"
End Function
'== TDeclare136
Option Explicit
Dim Date
Public Function Declare136() As String
    Declare136 = "ok"
End Function
'== TDeclare137
Option Explicit
Dim String
Public Function Declare137() As String
    Declare137 = "ok"
End Function
'== TDeclare138
Option Explicit
Dim Left
Public Function Declare138() As String
    Declare138 = "ok"
End Function
'== TDeclare139
Option Explicit
Dim Error
Public Function Declare139() As String
    Declare139 = "ok"
End Function
'== TDeclare140
Option Explicit
Dim Name
Public Function Declare140() As String
    Declare140 = "ok"
End Function
'== TDeclare141
Option Explicit
Dim x As Any
Public Function Declare141() As String
    Declare141 = "ok"
End Function
'== TDeclare142
Option Explicit
Dim x As Date, y As Decimal
Public Function Declare142() As String
    Declare142 = "ok"
End Function
'== TDeclare143
Option Explicit
Dim x As LongPtr
Public Function Declare143() As String
    Declare143 = "ok"
End Function
'== TDeclare144
Option Explicit
Dim x As Empty
Public Function Declare144() As String
    Declare144 = "ok"
End Function
'== TDeclare145
Option Explicit
Dim x As Null
Public Function Declare145() As String
    Declare145 = "ok"
End Function
'== TDeclare146
Option Explicit
Dim x As Variant * 5
Public Function Declare146() As String
    Declare146 = "ok"
End Function
'== TDeclare147
Option Explicit
Dim x() As Long, y(3) As Long, z(1 To 2, 3)
Public Function Declare147() As String
    Declare147 = "ok"
End Function
'== TDeclare148
Option Explicit
Dim x(n)
Public Function Declare148() As String
    Declare148 = "ok"
End Function
'== TDeclare149
Option Explicit
Event E()
Public Function Declare149() As String
    Declare149 = "ok"
End Function
'== TDeclare150
Option Explicit
Implements Collection
Public Function Declare150() As String
    Declare150 = "ok"
End Function
'== TDeclare151
Option Explicit
Public Function Declare151() As String
    Declare151 = "ok"
End Function
Friend Sub F(): End Sub
'== TDeclare152
Option Explicit
Dim x As Integer: Dim y
Public Function Declare152() As String
    Declare152 = "ok"
End Function
'== TDeclare153
Option Explicit
Dim x: x = 5
Public Function Declare153() As String
    Declare153 = "ok"
End Function
'== TDeclare154
Option Explicit
Type T
x As Long
End Type: Dim y
Public Function Declare154() As String
    Declare154 = "ok"
End Function
'== TDeclare155
Option Explicit
Attribute x = 5
Public Function Declare155() As String
    Declare155 = "ok"
End Function
'== TDeclare156
Option Explicit
Dim x As New Collection
Public Function Declare156() As String
    Declare156 = "ok"
End Function
'== TDeclare157
Option Explicit
Dim x As New Collection, y
Public Function Declare157() As String
    Declare157 = "ok"
End Function
'== TDeclare158
Option Explicit
Dim x(3) As New Collection
Public Function Declare158() As String
    Declare158 = "ok"
End Function
'== TDeclare159
Option Explicit
Dim x() As New Collection
Public Function Declare159() As String
    Declare159 = "ok"
End Function
'== TDeclare160
Option Explicit
Dim Dim
Public Function Declare160() As String
    Declare160 = "ok"
End Function
'== TDeclare161
Option Explicit
Dim (x)
Public Function Declare161() As String
    Declare161 = "ok"
End Function
'== TDeclareLib1
Option Explicit
Declare Sub F Lib "x" ()
Public Function DeclareLib1() As String
    DeclareLib1 = "ok"
End Function
'== TDeclareLib2
Option Explicit
Declare PtrSafe Sub F Lib "x" ()
Public Function DeclareLib2() As String
    DeclareLib2 = "ok"
End Function
'== TDeclareLib3
Option Explicit
Declare PtrSafe Sub F Lib x ()
Public Function DeclareLib3() As String
    DeclareLib3 = "ok"
End Function
'== TDeclareLib4
Option Explicit
Declare PtrSafe Sub F ()
Public Function DeclareLib4() As String
    DeclareLib4 = "ok"
End Function
'== TDeclareLib5
Option Explicit
Declare PtrSafe Function F Lib "x" Alias "y" (ByVal a As Any) As Long
Public Function DeclareLib5() As String
    DeclareLib5 = "ok"
End Function
'== TDeclareLib6
Option Explicit
Declare PtrSafe Function F Lib "x" (a As Any)
Public Function DeclareLib6() As String
    DeclareLib6 = "ok"
End Function
'== TDeclareLib7
Option Explicit
Declare PtrSafe Sub F Lib "x" (a As Any) As Long
Public Function DeclareLib7() As String
    DeclareLib7 = "ok"
End Function
'== TDeclareLib8
Option Explicit
Declare PtrSafe Sub F Lib "x" (Optional a)
Public Function DeclareLib8() As String
    DeclareLib8 = "ok"
End Function
'== TDeclareLib9
Option Explicit
Declare PtrSafe Sub F Lib "x" (ParamArray a())
Public Function DeclareLib9() As String
    DeclareLib9 = "ok"
End Function
'== TDeclareLib10
Option Explicit
Declare PtrSafe Sub F Lib "x" (a As String * 5)
Public Function DeclareLib10() As String
    DeclareLib10 = "ok"
End Function
'== TDeclareLib11
Option Explicit
Declare PtrSafe Sub F Lib "nope" ()
Public Function DeclareLib11() As String
    DeclareLib11 = "ok"
    F 1
End Function
'== TDeclareLib12
Option Explicit
Declare PtrSafe Sub F Lib "nope" (a As Long)
Public Function DeclareLib12() As String
    DeclareLib12 = "ok"
    Dim n As Integer: F n
End Function
'== TDeclareLib13
Option Explicit
Declare PtrSafe Sub F Lib "nope" (a As Any)
Public Function DeclareLib13() As String
    DeclareLib13 = "ok"
    F ByVal 5
End Function
'== TDeclareLib14
Option Explicit
Declare PtrSafe Sub F Lib "nope" ()
Public Function DeclareLib14() As String
    DeclareLib14 = "ok"
    F
End Function
'== TDeclareLib15
Option Explicit
Declare PtrSafe Function F Lib "nope" ()
Public Function DeclareLib15() As String
    DeclareLib15 = "ok"
    Dim x: x = F
End Function
'== TDeclareLib16
Option Explicit
Declare PtrSafe Sub F Lib "nope" (ByVal a As Long)
Public Function DeclareLib16() As String
    DeclareLib16 = "ok"
    F "a"
End Function
'== TDeclareLib17
Option Explicit
Declare PtrSafe Sub F Lib "nope" (ByVal a As Any)
Public Function DeclareLib17() As String
    DeclareLib17 = "ok"
    F Nothing
End Function
'== TDeclareLib18
Option Explicit
Declare PtrSafe Sub F Lib "x" Alias "#5" ()
Public Function DeclareLib18() As String
    DeclareLib18 = "ok"
End Function
'== TDeclareLib19
Option Explicit
Declare PtrSafe Property F Lib "x" ()
Public Function DeclareLib19() As String
    DeclareLib19 = "ok"
End Function
'== TDeclareLib20
Option Explicit
Declare PtrSafe Sub F CDecl Lib "x" ()
Public Function DeclareLib20() As String
    DeclareLib20 = "ok"
End Function
'== TDeclareLib21
Option Explicit
Private Declare PtrSafe Sub F Lib "x" ()
Private Declare PtrSafe Sub F Lib "x" ()
Public Function DeclareLib21() As String
    DeclareLib21 = "ok"
End Function
'== TParameter1
Option Explicit
Public Function Parameter1() As String
    Parameter1 = "ok"
End Function
Sub F(Optional a, b): End Sub
'== TParameter2
Option Explicit
Public Function Parameter2() As String
    Parameter2 = "ok"
End Function
Sub F(Optional a, Optional b): End Sub
'== TParameter3
Option Explicit
Public Function Parameter3() As String
    Parameter3 = "ok"
End Function
Sub F(ParamArray a(), b): End Sub
'== TParameter4
Option Explicit
Public Function Parameter4() As String
    Parameter4 = "ok"
End Function
Sub F(ParamArray a() As Long): End Sub
'== TParameter5
Option Explicit
Public Function Parameter5() As String
    Parameter5 = "ok"
End Function
Sub F(ParamArray a): End Sub
'== TParameter6
Option Explicit
Public Function Parameter6() As String
    Parameter6 = "ok"
End Function
Sub F(ParamArray a() As Variant): End Sub
'== TParameter7
Option Explicit
Public Function Parameter7() As String
    Parameter7 = "ok"
End Function
Sub F(Optional a, ParamArray b()): End Sub
'== TParameter8
Option Explicit
Public Function Parameter8() As String
    Parameter8 = "ok"
End Function
Sub F(ByVal ParamArray a()): End Sub
'== TParameter9
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Parameter9() As String
    Parameter9 = "ok"
End Function
Private Sub F(Optional r As Rec): End Sub
'== TParameter10
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Parameter10() As String
    Parameter10 = "ok"
End Function
Private Sub F(ByVal r As Rec): End Sub
'== TParameter11
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Parameter11() As String
    Parameter11 = "ok"
End Function
Public Sub F(r As Rec): End Sub
'== TParameter12
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Parameter12() As String
    Parameter12 = "ok"
End Function
Private Function F() As Rec: End Function
'== TParameter13
Option Explicit
Public Function Parameter13() As String
    Parameter13 = "ok"
End Function
Sub F(Optional a = x): End Sub
'== TParameter14
Option Explicit
Public Function Parameter14() As String
    Parameter14 = "ok"
End Function
Sub F(Optional a = 5 + 1): End Sub
'== TParameter15
Option Explicit
Public Function Parameter15() As String
    Parameter15 = "ok"
End Function
Sub F(Optional a As Long = "x"): End Sub
'== TParameter16
Option Explicit
Public Function Parameter16() As String
    Parameter16 = "ok"
End Function
Sub F(Optional a As Long = "5"): End Sub
'== TParameter17
Option Explicit
Public Function Parameter17() As String
    Parameter17 = "ok"
End Function
Sub F(Optional a As Object = 5): End Sub
'== TParameter18
Option Explicit
Public Function Parameter18() As String
    Parameter18 = "ok"
End Function
Sub F(Optional a As Object = Nothing): End Sub
'== TParameter19
Option Explicit
Public Function Parameter19() As String
    Parameter19 = "ok"
End Function
Sub F(Optional a As Collection): End Sub
'== TParameter20
Option Explicit
Public Function Parameter20() As String
    Parameter20 = "ok"
End Function
Sub F(Optional a() As Long): End Sub
'== TParameter21
Option Explicit
Public Function Parameter21() As String
    Parameter21 = "ok"
End Function
Sub F(Optional a As Integer = 40000): End Sub
'== TParameter22
Option Explicit
Public Function Parameter22() As String
    Parameter22 = "ok"
End Function
Sub F(a = 5): End Sub
'== TParameter23
Option Explicit
Public Function Parameter23() As String
    Parameter23 = "ok"
End Function
Sub F(ByVal a() As Long): End Sub
'== TParameter24
Option Explicit
Public Function Parameter24() As String
    Parameter24 = "ok"
End Function
Sub F(a(5) As Long): End Sub
'== TParameter25
Option Explicit
Public Function Parameter25() As String
    Parameter25 = "ok"
End Function
Sub F(a As String * 5): End Sub
'== TParameter26
Option Explicit
Public Function Parameter26() As String
    Parameter26 = "ok"
End Function
Sub F(a As New Collection): End Sub
'== TParameter27
Option Explicit
Public Function Parameter27() As String
    Parameter27 = "ok"
End Function
Sub F(a%): End Sub
'== TParameter28
Option Explicit
Public Function Parameter28() As String
    Parameter28 = "ok"
End Function
Sub F(a% As Integer): End Sub
'== TParameter29
Option Explicit
Public Function Parameter29() As String
    Parameter29 = "ok"
End Function
Sub F(ByRef ByVal a): End Sub
'== TParameter30
Option Explicit
Public Function Parameter30() As String
    Parameter30 = "ok"
End Function
Sub F(ByVal Optional a): End Sub
'== TParameter31
Option Explicit
Public Function Parameter31() As String
    Parameter31 = "ok"
End Function
Sub F(Optional ByVal a): End Sub
'== TParameter32
Option Explicit
Public Function Parameter32() As String
    Parameter32 = "ok"
End Function
Sub F(a,): End Sub
'== TParameter33
Option Explicit
Public Function Parameter33() As String
    Parameter33 = "ok"
End Function
Sub F(,a): End Sub
'== TParameter34
Option Explicit
Public Function Parameter34() As String
    Parameter34 = "ok"
End Function
Sub F(a b): End Sub
'== TParameter35
Option Explicit
Public Function Parameter35() As String
    Parameter35 = "ok"
End Function
Sub F(a: End Sub
'== TParameter36
Option Explicit
Public Function Parameter36() As String
    Parameter36 = "ok"
End Function
Sub F: End Sub
'== TParameter37
Option Explicit
Public Function Parameter37() As String
    Parameter37 = "ok"
End Function
Sub F a: End Sub
'== TParameter38
Option Explicit
Public Function Parameter38() As String
    Parameter38 = "ok"
End Function
Sub F(5): End Sub
'== TParameter39
Option Explicit
Public Function Parameter39() As String
    Parameter39 = "ok"
End Function
Sub (a): End Sub
'== TParameter40
Option Explicit
Public Function Parameter40() As String
    Parameter40 = "ok"
End Function
Sub F(a As Any): End Sub
'== TParameter41
Option Explicit
Public Function Parameter41() As String
    Parameter41 = "ok"
End Function
Sub F(a.b): End Sub
'== TParameter42
Option Explicit
Public Function Parameter42() As String
    Parameter42 = "ok"
End Function
Function F%(): End Function
'== TParameter43
Option Explicit
Public Function Parameter43() As String
    Parameter43 = "ok"
End Function
Function F%() As Integer: End Function
'== TParameter44
Option Explicit
Public Function Parameter44() As String
    Parameter44 = "ok"
End Function
Sub F%(): End Sub
'== TParameter45
Option Explicit
Public Function Parameter45() As String
    Parameter45 = "ok"
End Function
Property Get P() As Long: End Property
Property Let P(v As String): End Property
'== TParameter46
Option Explicit
Public Function Parameter46() As String
    Parameter46 = "ok"
End Function
Property Get P() As Long: End Property
Property Let P(v As Long): End Property
'== TParameter47
Option Explicit
Public Function Parameter47() As String
    Parameter47 = "ok"
End Function
Property Get P(i) As Long: End Property
Property Let P(v As Long): End Property
'== TParameter48
Option Explicit
Public Function Parameter48() As String
    Parameter48 = "ok"
End Function
Property Get P(i As Long) As Long: End Property
Property Let P(i As Integer, v As Long): End Property
'== TParameter49
Option Explicit
Public Function Parameter49() As String
    Parameter49 = "ok"
End Function
Property Get P(i) As Long: End Property
Property Let P(j, v As Long): End Property
'== TParameter50
Option Explicit
Public Function Parameter50() As String
    Parameter50 = "ok"
End Function
Property Get P(ByVal i) As Long: End Property
Property Let P(i, v As Long): End Property
'== TParameter51
Option Explicit
Public Function Parameter51() As String
    Parameter51 = "ok"
End Function
Property Get P(Optional i) As Long: End Property
Property Let P(i, v As Long): End Property
'== TParameter52
Option Explicit
Public Function Parameter52() As String
    Parameter52 = "ok"
End Function
Property Let P(): End Property
'== TParameter53
Option Explicit
Public Function Parameter53() As String
    Parameter53 = "ok"
End Function
Property Set P(): End Property
'== TParameter54
Option Explicit
Public Function Parameter54() As String
    Parameter54 = "ok"
End Function
Property Set P(v As Long): End Property
'== TParameter55
Option Explicit
Public Function Parameter55() As String
    Parameter55 = "ok"
End Function
Property Set P(v): End Property
'== TParameter56
Option Explicit
Public Function Parameter56() As String
    Parameter56 = "ok"
End Function
Property Set P(v As Object): End Property
Property Get P() As Collection: End Property
'== TParameter57
Option Explicit
Public Function Parameter57() As String
    Parameter57 = "ok"
End Function
Property Set P(v As Object): End Property
Property Let P(v As Object): End Property
'== TParameter58
Option Explicit
Public Function Parameter58() As String
    Parameter58 = "ok"
End Function
Property Set P(v As Collection): End Property
Property Get P() As Long: End Property
'== TParameter59
Option Explicit
Public Function Parameter59() As String
    Parameter59 = "ok"
End Function
Property Let P(v) As Long: End Property
'== TParameter60
Option Explicit
Public Function Parameter60() As String
    Parameter60 = "ok"
End Function
Property P(): End Property
'== TParameter61
Option Explicit
Public Function Parameter61() As String
    Parameter61 = "ok"
End Function
Property Get P: End Property
'== TParameter62
Option Explicit
Public Function Parameter62() As String
    Parameter62 = "ok"
End Function
Property Let P(Optional v): End Property
'== TParameter63
Option Explicit
Public Function Parameter63() As String
    Parameter63 = "ok"
End Function
Property Let P(ParamArray v()): End Property
'== TParameter64
Option Explicit
Public Function Parameter64() As String
    Parameter64 = "ok"
End Function
Private Property Get P(): End Property
Public Property Let P(v): End Property
'== TParameter65
Option Explicit
Public Function Parameter65() As String
    Parameter65 = "ok"
End Function
Static Sub F(): End Sub
'== TParameter66
Option Explicit
Public Function Parameter66() As String
    Parameter66 = "ok"
End Function
Private Static Sub F(): End Sub
'== TParameter67
Option Explicit
Public Function Parameter67() As String
    Parameter67 = "ok"
End Function
Static Private Sub F(): End Sub
'== TParameter68
Option Explicit
Public Function Parameter68() As String
    Parameter68 = "ok"
End Function
Public Private Sub F(): End Sub
'== TParameter69
Option Explicit
Public Function Parameter69() As String
    Parameter69 = "ok"
End Function
Sub F(): Public x: End Sub
'== TParameter70
Option Explicit
Public Function Parameter70() As String
    Parameter70 = "ok"
End Function
Sub F(): Private x: End Sub
'== TParameter71
Option Explicit
Public Function Parameter71() As String
    Parameter71 = "ok"
End Function
Sub F(): Private Const x = 1: End Sub
'== TParameter72
Option Explicit
Public Function Parameter72() As String
    Parameter72 = "ok"
End Function
Sub F()
Type T
x As Long
End Type
End Sub
'== TParameter73
Option Explicit
Public Function Parameter73() As String
    Parameter73 = "ok"
End Function
Sub F()
Enum T
x
End Enum
End Sub
'== TParameter74
Option Explicit
Public Function Parameter74() As String
    Parameter74 = "ok"
End Function
Sub F()
Declare PtrSafe Sub G Lib "x" ()
End Sub
'== TParameter75
Option Explicit
Public Function Parameter75() As String
    Parameter75 = "ok"
End Function
Sub F()
Option Explicit
End Sub
'== TParameter76
Option Explicit
Public Function Parameter76() As String
    Parameter76 = "ok"
End Function
Sub F()
DefInt A
End Sub
'== TParameter77
Option Explicit
Public Function Parameter77() As String
    Parameter77 = "ok"
End Function
Sub F()
Implements Collection
End Sub
'== TParameter78
Option Explicit
Public Function Parameter78() As String
    Parameter78 = "ok"
End Function
Sub F()
Dim WithEvents x As Collection
End Sub
'== TParameter79
Option Explicit
Public Function Parameter79() As String
    Parameter79 = "ok"
End Function
Sub F()
Global x
End Sub
'== TParameter80
Option Explicit
Public Function Parameter80() As String
    Parameter80 = "ok"
End Function
Sub If(): End Sub
'== TParameter81
Option Explicit
Public Function Parameter81() As String
    Parameter81 = "ok"
End Function
Sub Date(): End Sub
'== TParameter82
Option Explicit
Public Function Parameter82() As String
    Parameter82 = "ok"
End Function
Sub Error(): End Sub
'== TParameter83
Option Explicit
Public Function Parameter83() As String
    Parameter83 = "ok"
End Function
Sub Class_Initialize(x): End Sub
'== TParameter84
Option Explicit
Public Function Parameter84() As String
    Parameter84 = "ok"
End Function
Sub ä(): End Sub
'== TParameter85
Option Explicit
Public Function Parameter85() As String
    Parameter85 = "ok"
End Function
Sub F(Me): End Sub
'== TParameter86
Option Explicit
Public Function Parameter86() As String
    Parameter86 = "ok"
End Function
Sub F(ByVal v As Variant * 5): End Sub
'== TParameter87
Option Explicit
Public Function Parameter87() As String
    Parameter87 = "ok"
End Function
Sub F(a As Nope): End Sub
'== TParameter88
Option Explicit
Public Function Parameter88() As String
    Parameter88 = "ok"
End Function
Sub F(ByVal a As Collection, ByRef b As Object, c() As String): End Sub
