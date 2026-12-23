' Compiled one by one: every module is a program of its own, with those whose names begin with its name and "_".
' What does not compile answers with the words of Excel's message; what does, with "ok".
'== TSyntax1
Option Explicit
Public Function Syntax1() As String
    Syntax1 = "ok"
    Dim x: x =
End Function
'== TSyntax2
Option Explicit
Public Function Syntax2() As String
    Syntax2 = "ok"
    Dim x: x = 1 +
End Function
'== TSyntax3
Option Explicit
Public Function Syntax3() As String
    Syntax3 = "ok"
    Dim x: x = (1
End Function
'== TSyntax4
Option Explicit
Public Function Syntax4() As String
    Syntax4 = "ok"
    Dim x: x = 1)
End Function
'== TSyntax5
Option Explicit
Public Function Syntax5() As String
    Syntax5 = "ok"
    Dim x: If x
End Function
'== TSyntax6
Option Explicit
Public Function Syntax6() As String
    Syntax6 = "ok"
    Dim x: 5 = x
End Function
'== TSyntax7
Option Explicit
Public Function Syntax7() As String
    Syntax7 = "ok"
    Dim x: x + = 5
End Function
'== TSyntax8
Option Explicit
Public Function Syntax8() As String
    Syntax8 = "ok"
    Dim x: x == 5
End Function
'== TSyntax9
Option Explicit
Public Function Syntax9() As String
    Syntax9 = "ok"
    Dim x: x++
End Function
'== TSyntax10
Option Explicit
Public Function Syntax10() As String
    Syntax10 = "ok"
    Dim x: x += 5
End Function
'== TSyntax11
Option Explicit
Public Function Syntax11() As String
    Syntax11 = "ok"
    Dim x: x = #13/13/2000#
End Function
'== TSyntax12
Option Explicit
Public Function Syntax12() As String
    Syntax12 = "ok"
    Dim x: x = #1/2/2000
End Function
'== TSyntax13
Option Explicit
Public Function Syntax13() As String
    Syntax13 = "ok"
    Dim x: x = &HGG
End Function
'== TSyntax14
Option Explicit
Public Function Syntax14() As String
    Syntax14 = "ok"
    Dim x: x = &H
End Function
'== TSyntax15
Option Explicit
Public Function Syntax15() As String
    Syntax15 = "ok"
    Dim x: x = 1e400
End Function
'== TSyntax16
Option Explicit
Public Function Syntax16() As String
    Syntax16 = "ok"
    Dim x: x = "abc
End Function
'== TSyntax17
Option Explicit
Public Function Syntax17() As String
    Syntax17 = "ok"
    Debug.Nope 1
End Function
'== TSyntax18
Option Explicit
Public Function Syntax18() As String
    Syntax18 = "ok"
    Debug.Print 1; 2
End Function
'== TSyntax19
Option Explicit
Public Function Syntax19() As String
    Syntax19 = "ok"
    Dim x: x = a b
End Function
'== TSyntax20
Option Explicit
Public Function Syntax20() As String
    Syntax20 = "ok"
    Dim x: x = 1 2
End Function
'== TSyntax21
Option Explicit
Public Function Syntax21() As String
    Syntax21 = "ok"
    Call 5
End Function
'== TSyntax22
Option Explicit
Public Function Syntax22() As String
    Syntax22 = "ok"
    Dim x: x.
End Function
'== TSyntax23
Option Explicit
Public Function Syntax23() As String
    Syntax23 = "ok"
    Dim x: x = .5.5
End Function
'== TSyntax24
Option Explicit
Public Function Syntax24() As String
    Syntax24 = "ok"
    Dim
End Function
'== TSyntax25
Option Explicit
Public Function Syntax25() As String
    Syntax25 = "ok"
    Do Whlie True
    Loop
End Function
'== TSyntax26
Option Explicit
Public Function Syntax26() As String
    Syntax26 = "ok"
    Let 5 = 5
End Function
'== TSyntax27
Option Explicit
Public Function Syntax27() As String
    Syntax27 = "ok"
    Set x
End Function
'== TSyntax28
Option Explicit
Public Function Syntax28() As String
    Syntax28 = "ok"
    Set
End Function
'== TSyntax29
Option Explicit
Public Function Syntax29() As String
    Syntax29 = "ok"
    Dim x: Let x = 5
End Function
'== TSyntax30
Option Explicit
Public Function Syntax30() As String
    Syntax30 = "ok"
    Let
End Function
'== TSyntax31
Option Explicit
Public Function Syntax31() As String
    Syntax31 = "ok"
    Dim x: Mid("abc", 1) = "x"
End Function
'== TSyntax32
Option Explicit
Public Function Syntax32() As String
    Syntax32 = "ok"
    Dim s As String: Mid(s, 1) = "x"
End Function
'== TSyntax33
Option Explicit
Public Function Syntax33() As String
    Syntax33 = "ok"
    Dim s As String: Mid$(s, 1, 1) = "x"
End Function
'== TSyntax34
Option Explicit
Public Function Syntax34() As String
    Syntax34 = "ok"
    Dim s As String: Mid(s) = "x"
End Function
'== TSyntax35
Option Explicit
Public Function Syntax35() As String
    Syntax35 = "ok"
    Dim s As String: MidB(s, 1) = "x"
End Function
'== TSyntax36
Option Explicit
Public Function Syntax36() As String
    Syntax36 = "ok"
    Dim x: x = "a" "b"
End Function
'== TSyntax37
Option Explicit
Public Function Syntax37() As String
    Syntax37 = "ok"
    Dim x: x = 5 Mod
End Function
'== TSyntax38
Option Explicit
Public Function Syntax38() As String
    Syntax38 = "ok"
    Dim x: x = Not
End Function
'== TSyntax39
Option Explicit
Public Function Syntax39() As String
    Syntax39 = "ok"
    Dim x: x = -
End Function
'== TSyntax40
Option Explicit
Public Function Syntax40() As String
    Syntax40 = "ok"
    Dim x: x = - - 5
End Function
'== TSyntax41
Option Explicit
Public Function Syntax41() As String
    Syntax41 = "ok"
    Dim x: x = 5 + -5
End Function
'== TSyntax42
Option Explicit
Public Function Syntax42() As String
    Syntax42 = "ok"
    Dim x: x = 5 Not 5
End Function
'== TSyntax43
Option Explicit
Public Function Syntax43() As String
    Syntax43 = "ok"
    Dim x: x = 2 ^ -1
End Function
'== TSyntax44
Option Explicit
Public Function Syntax44() As String
    Syntax44 = "ok"
    Dim x: x = -2 ^ -2
End Function
'== TSyntax45
Option Explicit
Public Function Syntax45() As String
    Syntax45 = "ok"
    Print "a"
End Function
'== TSyntax46
Option Explicit
Public Function Syntax46() As String
    Syntax46 = "ok"
    ? 5
End Function
'== TSyntax47
Option Explicit
Public Function Syntax47() As String
    Syntax47 = "ok"
    Dim x: x = 40000%
End Function
'== TSyntax48
Option Explicit
Public Function Syntax48() As String
    Syntax48 = "ok"
    Dim x: x = &H1FFFFFFFF&
End Function
'== TSyntax49
Option Explicit
Public Function Syntax49() As String
    Syntax49 = "ok"
    Dim x: x = 99999999999
End Function
'== TSyntax50
Option Explicit
Public Function Syntax50() As String
    Syntax50 = "ok"
    Dim x: x = 1.5%
End Function
'== TSyntax51
Option Explicit
Public Function Syntax51() As String
    Syntax51 = "ok"
    Dim x: x = 32768%
End Function
'== TSyntax52
Option Explicit
Public Function Syntax52() As String
    Syntax52 = "ok"
    Dim x: x = 3000000000&
End Function
'== TSyntax53
Option Explicit
Public Function Syntax53() As String
    Syntax53 = "ok"
    Dim x: x = 1e40!
End Function
'== TSyntax54
Option Explicit
Public Function Syntax54() As String
    Syntax54 = "ok"
    Dim x: x = &H1FFFFFFFF
End Function
'== TSyntax55
Option Explicit
Public Function Syntax55() As String
    Syntax55 = "ok"
    Dim x: x = &HFFFFFFFFFFFFFFFFF^
End Function
'== TSyntax56
Option Explicit
Public Function Syntax56() As String
    Syntax56 = "ok"
    Dim x: x = 10000000000000000000^
End Function
'== TSyntax57
Option Explicit
Public Function Syntax57() As String
    Syntax57 = "ok"
    Dim x: x = 1e20@
End Function
'== TSyntax58
Option Explicit
Public Function Syntax58() As String
    Syntax58 = "ok"
    Dim x: x = &O8
End Function
'== TSyntax59
Option Explicit
Public Function Syntax59() As String
    Syntax59 = "ok"
    Dim x: x = &8
End Function
'== TSyntax60
Option Explicit
Public Function Syntax60() As String
    Syntax60 = "ok"
    Dim x: x = &17
End Function
'== TSyntax61
Option Explicit
Public Function Syntax61() As String
    Syntax61 = "ok"
    Dim x: x = 1_000
End Function
'== TSyntax62
Option Explicit
Public Function Syntax62() As String
    Syntax62 = "ok"
    Dim x: x = 'a'
End Function
'== TSyntax63
Option Explicit
Public Function Syntax63() As String
    Syntax63 = "ok"
    Dim x: x = {1}
End Function
'== TSyntax64
Option Explicit
Public Function Syntax64() As String
    Syntax64 = "ok"
    Dim x: x = ~5
End Function
'== TSyntax65
Option Explicit
Public Function Syntax65() As String
    Syntax65 = "ok"
    Dim x: x = §
End Function
'== TSyntax66
Option Explicit
Public Function Syntax66() As String
    Syntax66 = "ok"
    Dim x: x = $5
End Function
'== TSyntax67
Option Explicit
Public Function Syntax67() As String
    Syntax67 = "ok"
    Dim x: x = @
End Function
'== TSyntax68
Option Explicit
Public Function Syntax68() As String
    Syntax68 = "ok"
    Dim x: x = 5 \ 2
End Function
'== TSyntax69
Option Explicit
Public Function Syntax69() As String
    Syntax69 = "ok"
    Dim x: x = 5 / / 2
End Function
'== TSyntax70
Option Explicit
Public Function Syntax70() As String
    Syntax70 = "ok"
    Dim x: x = a..b
End Function
'== TSyntax71
Option Explicit
Public Function Syntax71() As String
    Syntax71 = "ok"
    Dim x: x = x!
End Function
'== TSyntax72
Option Explicit
Public Function Syntax72() As String
    Syntax72 = "ok"
    Dim x: x = x%
End Function
'== TSyntax73
Option Explicit
Public Function Syntax73() As String
    Syntax73 = "ok"
    Dim x As Long: x = x%
End Function
'== TSyntax74
Option Explicit
Public Function Syntax74() As String
    Syntax74 = "ok"
    Dim x As Integer: x% = x%
End Function
'== TSyntax75
Option Explicit
Public Function Syntax75() As String
    Syntax75 = "ok"
    Dim x$: x = x%
End Function
'== TSyntax76
Option Explicit
Public Function Syntax76() As String
    Syntax76 = "ok"
    Dim x$: x = x$: x$ = x
End Function
'== TSyntax77
Option Explicit
Public Function Syntax77() As String
    Syntax77 = "ok"
    GoTo
End Function
'== TSyntax78
Option Explicit
Public Function Syntax78() As String
    Syntax78 = "ok"
    GoSub
End Function
'== TSyntax79
Option Explicit
Public Function Syntax79() As String
    Syntax79 = "ok"
    On 1
End Function
'== TSyntax80
Option Explicit
Public Function Syntax80() As String
    Syntax80 = "ok"
    On 1 GoTo
End Function
'== TSyntax81
Option Explicit
Public Function Syntax81() As String
    Syntax81 = "ok"
    Exit Fnction
End Function
'== TSyntax82
Option Explicit
Public Function Syntax82() As String
    Syntax82 = "ok"
    Dim x: x = 5: : x = 6
End Function
'== TSyntax83
Option Explicit
Public Function Syntax83() As String
    Syntax83 = "ok"
    : : :
End Function
'== TSyntax84
Option Explicit
Public Function Syntax84() As String
    Syntax84 = "ok"
    Dim x: x = 5;
End Function
'== TSyntax85
Option Explicit
Public Function Syntax85() As String
    Syntax85 = "ok"
    Dim x, y: x, y = 5
End Function
'== TSyntax86
Option Explicit
Public Function Syntax86() As String
    Syntax86 = "ok"
    Dim x: (x) = 5
End Function
'== TSyntax87
Option Explicit
Public Function Syntax87() As String
    Syntax87 = "ok"
    Dim x: x = (5)
End Function
'== TSyntax88
Option Explicit
Public Function Syntax88() As String
    Syntax88 = "ok"
    Dim x: (x)
End Function
'== TSyntax89
Option Explicit
Public Function Syntax89() As String
    Syntax89 = "ok"
    Dim x: x (5)
End Function
'== TSyntax90
Option Explicit
Public Function Syntax90() As String
    Syntax90 = "ok"
    Dim x: x = [
End Function
'== TSyntax91
Option Explicit
Public Function Syntax91() As String
    Syntax91 = "ok"
    Dim x: x = ]
End Function
'== TSyntax92
Option Explicit
Public Function Syntax92() As String
    Syntax92 = "ok"
    [a b] = 5
End Function
'== TSyntax93
Option Explicit
Public Function Syntax93() As String
    Syntax93 = "ok"
    Dim [a b]: [a b] = 5
End Function
'== TSyntax94
Option Explicit
Public Function Syntax94() As String
    Syntax94 = "ok"
    Dim [If]: [If] = 5
End Function
'== TSyntax95
Option Explicit
Public Function Syntax95() As String
    Syntax95 = "ok"
    If = 5
End Function
'== TSyntax96
Option Explicit
Public Function Syntax96() As String
    Syntax96 = "ok"
    Dim x: If: x = 5
End Function
'== TSyntax97
Option Explicit
Public Function Syntax97() As String
    Syntax97 = "ok"
    Loop = 5
End Function
'== TSyntax98
Option Explicit
Public Function Syntax98() As String
    Syntax98 = "ok"
    Dim Loop
End Function
'== TSyntax99
Option Explicit
Public Function Syntax99() As String
    Syntax99 = "ok"
    Dim Is
End Function
'== TSyntax100
Option Explicit
Public Function Syntax100() As String
    Syntax100 = "ok"
    Dim x: x = Is
End Function
'== TSyntax101
Option Explicit
Public Function Syntax101() As String
    Syntax101 = "ok"
    Dim x: x = TypeOf
End Function
'== TSyntax102
Option Explicit
Public Function Syntax102() As String
    Syntax102 = "ok"
    Dim x: x = New
End Function
'== TSyntax103
Option Explicit
Public Function Syntax103() As String
    Syntax103 = "ok"
    New Collection
End Function
'== TSyntax104
Option Explicit
Public Function Syntax104() As String
    Syntax104 = "ok"
    Dim x: x = x.New
End Function
'== TSyntax105
Option Explicit
Public Function Syntax105() As String
    Syntax105 = "ok"
    Dim x: x = 5 Is
End Function
'== TSyntax106
Option Explicit
Public Function Syntax106() As String
    Syntax106 = "ok"
    Dim x: x = x Is Nothing Is Nothing
End Function
'== TSyntax107
Option Explicit
Public Function Syntax107() As String
    Syntax107 = "ok"
    Dim x: x = 1 < 2 < 3
End Function
'== TSyntax108
Option Explicit
Public Function Syntax108() As String
    Syntax108 = "ok"
    Dim x: x = 1 >< 2
End Function
'== TSyntax109
Option Explicit
Public Function Syntax109() As String
    Syntax109 = "ok"
    Dim x: x = 1 => 2
End Function
'== TSyntax110
Option Explicit
Public Function Syntax110() As String
    Syntax110 = "ok"
    Dim x: x = 1 =< 2
End Function
'== TSyntax111
Option Explicit
Public Function Syntax111() As String
    Syntax111 = "ok"
    Dim x: x = 1 < > 2
End Function
'== TSyntax112
Option Explicit
Public Function Syntax112() As String
    Syntax112 = "ok"
    Dim x: x = 1 > = 2
End Function
'== TSyntax113
Option Explicit
Public Function Syntax113() As String
    Syntax113 = "ok"
    Dim x: x = 1 < = 2
End Function
'== TSyntax114
Option Explicit
Public Function Syntax114() As String
    Syntax114 = "ok"
    Dim x: x = "a" Like
End Function
'== TSyntax115
Option Explicit
Public Function Syntax115() As String
    Syntax115 = "ok"
    Dim x: x = "a" & 
End Function
'== TSyntax116
Option Explicit
Public Function Syntax116() As String
    Syntax116 = "ok"
    Dim x: x = 1&2
End Function
'== TSyntax117
Option Explicit
Public Function Syntax117() As String
    Syntax117 = "ok"
    Dim x: x = 1 &2
End Function
'== TSyntax118
Option Explicit
Public Function Syntax118() As String
    Syntax118 = "ok"
    Dim x: x = "a"&"b"
End Function
'== TSyntax119
Option Explicit
Public Function Syntax119() As String
    Syntax119 = "ok"
    Dim x: x = x&"b"
End Function
'== TSyntax120
Option Explicit
Public Function Syntax120() As String
    Syntax120 = "ok"
    Dim x: x = x &"b"
End Function
'== TSyntax121
Option Explicit
Public Function Syntax121() As String
    Syntax121 = "ok"
    Rem x = 
End Function
'== TSyntax122
Option Explicit
Public Function Syntax122() As String
    Syntax122 = "ok"
    Dim x: x = 5 Rem y
End Function
'== TSyntax123
Option Explicit
Public Function Syntax123() As String
    Syntax123 = "ok"
    Dim x: x = 5: Rem y =
End Function
'== TSyntax124
Option Explicit
Public Function Syntax124() As String
    Syntax124 = "ok"
    Dim x: x = 5 ' y =
End Function
'== TSyntax125
Option Explicit
Public Function Syntax125() As String
    Syntax125 = "ok"
    Dim Rem
End Function
'== TSyntax126
Option Explicit
Public Function Syntax126() As String
    Syntax126 = "ok"
    End Fnction
End Function
'== TSyntax127
Option Explicit
Public Function Syntax127() As String
    Syntax127 = "ok"
    Dim x: x = 5 _
    + 6
End Function
'== TSyntax128
Option Explicit
Public Function Syntax128() As String
    Syntax128 = "ok"
    Dim x: x = 5 _

    + 6
End Function
'== TSyntax129
Option Explicit
Public Function Syntax129() As String
    Syntax129 = "ok"
    Dim x: x = "a _
    b"
End Function
'== TSyntax130
Option Explicit
Public Function Syntax130() As String
    Syntax130 = "ok"
    Dim x: x = 5 ' a _
    + 6 =
End Function
'== TSyntax131
Option Explicit
Public Function Syntax131() As String
    Syntax131 = "ok"
    Dim x: x = 5_
    + 6
End Function
'== TSyntax132
Option Explicit
Public Function Syntax132() As String
    Syntax132 = "ok"
    Beep 5
End Function
'== TSyntax133
Option Explicit
Public Function Syntax133() As String
    Syntax133 = "ok"
    Beep()
End Function
'== TSyntax134
Option Explicit
Public Function Syntax134() As String
    Syntax134 = "ok"
    Error 5
End Function
'== TSyntax135
Option Explicit
Public Function Syntax135() As String
    Syntax135 = "ok"
    Error
End Function
'== TSyntax136
Option Explicit
Public Function Syntax136() As String
    Syntax136 = "ok"
    Dim x: x = Error
End Function
'== TSyntax137
Option Explicit
Public Function Syntax137() As String
    Syntax137 = "ok"
    Dim x: x = Error(5)
End Function
'== TSyntax138
Option Explicit
Public Function Syntax138() As String
    Syntax138 = "ok"
    Dim x: x = Date
End Function
'== TSyntax139
Option Explicit
Public Function Syntax139() As String
    Syntax139 = "ok"
    Date = 5
End Function
'== TSyntax140
Option Explicit
Public Function Syntax140() As String
    Syntax140 = "ok"
    Date
End Function
'== TSyntax141
Option Explicit
Public Function Syntax141() As String
    Syntax141 = "ok"
    Dim x: x = Time$
End Function
'== TSyntax142
Option Explicit
Public Function Syntax142() As String
    Syntax142 = "ok"
    Dim x: x = String(3, "a")
End Function
'== TSyntax143
Option Explicit
Public Function Syntax143() As String
    Syntax143 = "ok"
    Dim x: x = String
End Function
'== TSyntax144
Option Explicit
Public Function Syntax144() As String
    Syntax144 = "ok"
    Dim x: x = Input(1, #1)
End Function
'== TSyntax145
Option Explicit
Public Function Syntax145() As String
    Syntax145 = "ok"
    Dim x: x = Input(1, 1)
End Function
'== TSyntax146
Option Explicit
Public Function Syntax146() As String
    Syntax146 = "ok"
    Dim x: x = Input
End Function
'== TSyntax147
Option Explicit
Public Function Syntax147() As String
    Syntax147 = "ok"
    Dim x: x = Chr$
End Function
'== TSyntax148
Option Explicit
Public Function Syntax148() As String
    Syntax148 = "ok"
    Dim x: x = Chr$()
End Function
'== TSyntax149
Option Explicit
Public Function Syntax149() As String
    Syntax149 = "ok"
    Dim x: x = Len
End Function
'== TSyntax150
Option Explicit
Public Function Syntax150() As String
    Syntax150 = "ok"
    Dim x: x = Len()
End Function
'== TSyntax151
Option Explicit
Public Function Syntax151() As String
    Syntax151 = "ok"
    Dim x As Long: x = Len(x)
End Function
'== TSyntax152
Option Explicit
Public Function Syntax152() As String
    Syntax152 = "ok"
    Dim x As Long, y: y = Len(x + 1)
End Function
'== TSyntax153
Option Explicit
Public Function Syntax153() As String
    Syntax153 = "ok"
    Dim x: x = CInt
End Function
'== TSyntax154
Option Explicit
Public Function Syntax154() As String
    Syntax154 = "ok"
    Dim x: x = CInt()
End Function
'== TSyntax155
Option Explicit
Public Function Syntax155() As String
    Syntax155 = "ok"
    Dim x: x = CInt(1, 2)
End Function
'== TSyntax156
Option Explicit
Public Function Syntax156() As String
    Syntax156 = "ok"
    Dim x: x = CInt(Expression:=5)
End Function
'== TSyntax157
Option Explicit
Public Function Syntax157() As String
    Syntax157 = "ok"
    Dim x: x = CDecl
End Function
'== TSyntax158
Option Explicit
Public Function Syntax158() As String
    Syntax158 = "ok"
    Dim x: x = IIf(1, 2)
End Function
'== TSyntax159
Option Explicit
Public Function Syntax159() As String
    Syntax159 = "ok"
    Dim x: x = Array(1, , 2)
End Function
'== TSyntax160
Option Explicit
Public Function Syntax160() As String
    Syntax160 = "ok"
    Dim x: x = Switch(1)
End Function
'== TSyntax161
Option Explicit
Public Function Syntax161() As String
    Syntax161 = "ok"
    Dim x: x = Choose(1)
End Function
'== TSyntax162
Option Explicit
Public Function Syntax162() As String
    Syntax162 = "ok"
    Dim x: x = LenB
End Function
'== TSyntax163
Option Explicit
Public Function Syntax163() As String
    Syntax163 = "ok"
    Dim x: x = Asc("")
End Function
'== TSyntax164
Option Explicit
Public Function Syntax164() As String
    Syntax164 = "ok"
    Dim x: x = Spc(5)
End Function
'== TSyntax165
Option Explicit
Public Function Syntax165() As String
    Syntax165 = "ok"
    Dim x: x = Tab(5)
End Function
'== TSyntax166
Option Explicit
Public Function Syntax166() As String
    Syntax166 = "ok"
    Debug.Print Spc(5); Tab; Tab(5), 6
End Function
'== TSyntax167
Option Explicit
Public Function Syntax167() As String
    Syntax167 = "ok"
    Debug.Print Spc
End Function
'== TSyntax168
Option Explicit
Public Function Syntax168() As String
    Syntax168 = "ok"
    Debug.Print 1,, 2;; 3
End Function
'== TSyntax169
Option Explicit
Public Function Syntax169() As String
    Syntax169 = "ok"
    Debug.Print , ;
End Function
'== TSyntax170
Option Explicit
Public Function Syntax170() As String
    Syntax170 = "ok"
    Debug.Print 1 2
End Function
'== TSyntax171
Option Explicit
Public Function Syntax171() As String
    Syntax171 = "ok"
    Debug.Print "a" "b"
End Function
'== TSyntax172
Option Explicit
Public Function Syntax172() As String
    Syntax172 = "ok"
    Debug.Print "a"5
End Function
'== TSyntax173
Option Explicit
Public Function Syntax173() As String
    Syntax173 = "ok"
    Debug.Print a:=5
End Function
'== TSyntax174
Option Explicit
Public Function Syntax174() As String
    Syntax174 = "ok"
    Debug.Assert
End Function
'== TSyntax175
Option Explicit
Public Function Syntax175() As String
    Syntax175 = "ok"
    Debug.Assert 1, 2
End Function
'== TSyntax176
Option Explicit
Public Function Syntax176() As String
    Syntax176 = "ok"
    Debug.Assert True
End Function
'== TSyntax177
Option Explicit
Public Function Syntax177() As String
    Syntax177 = "ok"
    Debug.Print(5)
End Function
'== TSyntax178
Option Explicit
Public Function Syntax178() As String
    Syntax178 = "ok"
    Debug.Print (5), (6)
End Function
'== TSyntax179
Option Explicit
Public Function Syntax179() As String
    Syntax179 = "ok"
    Dim x: x = Debug.Print
End Function
