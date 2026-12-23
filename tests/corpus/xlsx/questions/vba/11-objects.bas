' Compiled one by one: every module is a program of its own, with those whose names begin with its name and "_".
' What does not compile answers with the words of Excel's message; what does, with "ok".
'== TObject1
Option Explicit
Public Function Object1() As String
    Object1 = "ok"
    Dim x As Long: Set x = Nothing
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject1_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject1_Thing: Set Self = Me: End Property
'== TObject2
Option Explicit
Public Function Object2() As String
    Object2 = "ok"
    Dim o As Object: Set o = 5
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject2_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject2_Thing: Set Self = Me: End Property
'== TObject3
Option Explicit
Public Function Object3() As String
    Object3 = "ok"
    Dim v: Set v = 5
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject3_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject3_Thing: Set Self = Me: End Property
'== TObject4
Option Explicit
Public Function Object4() As String
    Object4 = "ok"
    Dim v, n As Long: Set v = n
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject4_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject4_Thing: Set Self = Me: End Property
'== TObject5
Option Explicit
Public Function Object5() As String
    Object5 = "ok"
    Dim c As Collection: Set c = Err
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject5_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject5_Thing: Set Self = Me: End Property
'== TObject6
Option Explicit
Public Function Object6() As String
    Object6 = "ok"
    Dim a() As Object: Set a = Nothing
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject6_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject6_Thing: Set Self = Me: End Property
'== TObject7
Option Explicit
Public Function Object7() As String
    Object7 = "ok"
    Dim t As TObject7_Thing: t = 5
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject7_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject7_Thing: Set Self = Me: End Property
'== TObject8
Option Explicit
Public Function Object8() As String
    Object8 = "ok"
    Dim t As New TObject8_Thing, x: x = t + 1
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject8_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject8_Thing: Set Self = Me: End Property
'== TObject9
Option Explicit
Public Function Object9() As String
    Object9 = "ok"
    Dim t As New TObject9_Thing, x: x = t
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject9_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject9_Thing: Set Self = Me: End Property
'== TObject10
Option Explicit
Public Function Object10() As String
    Object10 = "ok"
    Dim t As New TObject10_Thing, x As Long: x = t
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject10_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject10_Thing: Set Self = Me: End Property
'== TObject11
Option Explicit
Public Function Object11() As String
    Object11 = "ok"
    Dim x: Set x = New Long
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject11_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject11_Thing: Set Self = Me: End Property
'== TObject12
Option Explicit
Public Function Object12() As String
    Object12 = "ok"
    Dim x: Set x = New Nope
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject12_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject12_Thing: Set Self = Me: End Property
'== TObject13
Option Explicit
Public Function Object13() As String
    Object13 = "ok"
    Dim x: Set x = New VbMsgBoxResult
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject13_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject13_Thing: Set Self = Me: End Property
'== TObject14
Option Explicit
Public Function Object14() As String
    Object14 = "ok"
    Dim x: Set x = New ErrObject
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject14_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject14_Thing: Set Self = Me: End Property
'== TObject15
Option Explicit
Public Function Object15() As String
    Object15 = "ok"
    Dim x: Set x = New Object
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject15_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject15_Thing: Set Self = Me: End Property
'== TObject16
Option Explicit
Public Function Object16() As String
    Object16 = "ok"
    Dim x: x = New Collection
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject16_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject16_Thing: Set Self = Me: End Property
'== TObject17
Option Explicit
Public Function Object17() As String
    Object17 = "ok"
    Dim x As New Object
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject17_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject17_Thing: Set Self = Me: End Property
'== TObject18
Option Explicit
Public Function Object18() As String
    Object18 = "ok"
    Dim x As New Long
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject18_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject18_Thing: Set Self = Me: End Property
'== TObject19
Option Explicit
Public Function Object19() As String
    Object19 = "ok"
    Dim x As New ErrObject
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject19_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject19_Thing: Set Self = Me: End Property
'== TObject20
Option Explicit
Public Function Object20() As String
    Object20 = "ok"
    Dim x: x = 1 Is Nothing
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject20_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject20_Thing: Set Self = Me: End Property
'== TObject21
Option Explicit
Public Function Object21() As String
    Object21 = "ok"
    Dim n As Long, x: x = n Is Nothing
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject21_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject21_Thing: Set Self = Me: End Property
'== TObject22
Option Explicit
Public Function Object22() As String
    Object22 = "ok"
    Dim v, x: x = v Is Nothing
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject22_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject22_Thing: Set Self = Me: End Property
'== TObject23
Option Explicit
Public Function Object23() As String
    Object23 = "ok"
    Dim c As Collection, x: x = c Is 1
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject23_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject23_Thing: Set Self = Me: End Property
'== TObject24
Option Explicit
Public Function Object24() As String
    Object24 = "ok"
    Dim c As Collection, x: x = TypeOf c Is Nope
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject24_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject24_Thing: Set Self = Me: End Property
'== TObject25
Option Explicit
Public Function Object25() As String
    Object25 = "ok"
    Dim x: x = TypeOf 5 Is Collection
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject25_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject25_Thing: Set Self = Me: End Property
'== TObject26
Option Explicit
Public Function Object26() As String
    Object26 = "ok"
    Dim c As New Collection, x: x = TypeOf c Is Long
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject26_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject26_Thing: Set Self = Me: End Property
'== TObject27
Option Explicit
Public Function Object27() As String
    Object27 = "ok"
    Dim n As Long, x: x = TypeOf n Is Collection
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject27_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject27_Thing: Set Self = Me: End Property
'== TObject28
Option Explicit
Public Function Object28() As String
    Object28 = "ok"
    Dim v, x: x = TypeOf v Is Collection
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject28_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject28_Thing: Set Self = Me: End Property
'== TObject29
Option Explicit
Public Function Object29() As String
    Object29 = "ok"
    Dim c As New Collection, x: x = TypeOf c Is Object
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject29_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject29_Thing: Set Self = Me: End Property
'== TObject30
Option Explicit
Public Function Object30() As String
    Object30 = "ok"
    Dim c As New Collection, x: x = TypeOf c
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject30_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject30_Thing: Set Self = Me: End Property
'== TObject31
Option Explicit
Public Function Object31() As String
    Object31 = "ok"
    With 5
    End With
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject31_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject31_Thing: Set Self = Me: End Property
'== TObject32
Option Explicit
Public Function Object32() As String
    Object32 = "ok"
    Dim n As Long
    With n
    End With
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject32_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject32_Thing: Set Self = Me: End Property
'== TObject33
Option Explicit
Public Function Object33() As String
    Object33 = "ok"
    Dim s As String
    With s
    End With
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject33_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject33_Thing: Set Self = Me: End Property
'== TObject34
Option Explicit
Public Function Object34() As String
    Object34 = "ok"
    Dim v
    With v
    End With
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject34_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject34_Thing: Set Self = Me: End Property
'== TObject35
Option Explicit
Public Function Object35() As String
    Object35 = "ok"
    With New Collection
    .Add 1
    End With
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject35_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject35_Thing: Set Self = Me: End Property
'== TObject36
Option Explicit
Public Function Object36() As String
    Object36 = "ok"
    .x = 1
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject36_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject36_Thing: Set Self = Me: End Property
'== TObject37
Option Explicit
Public Function Object37() As String
    Object37 = "ok"
    Dim y: y = !a
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject37_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject37_Thing: Set Self = Me: End Property
'== TObject38
Option Explicit
Public Function Object38() As String
    Object38 = "ok"
    Dim y: y = .x
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject38_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject38_Thing: Set Self = Me: End Property
'== TObject39
Option Explicit
Public Function Object39() As String
    Object39 = "ok"
    Dim x: x = Nothing
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject39_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject39_Thing: Set Self = Me: End Property
'== TObject40
Option Explicit
Public Function Object40() As String
    Object40 = "ok"
    Dim c As Collection: If c = Nothing Then
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject40_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject40_Thing: Set Self = Me: End Property
'== TObject41
Option Explicit
Public Function Object41() As String
    Object41 = "ok"
    Dim x: x = 1 + Nothing
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject41_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject41_Thing: Set Self = Me: End Property
'== TObject42
Option Explicit
Public Function Object42() As String
    Object42 = "ok"
    Dim x: x = Not Nothing
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject42_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject42_Thing: Set Self = Me: End Property
'== TObject43
Option Explicit
Public Function Object43() As String
    Object43 = "ok"
    Dim x: x = AddressOf None
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject43_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject43_Thing: Set Self = Me: End Property
'== TObject44
Option Explicit
Public Function Object44() As String
    Object44 = "ok"
    Lpt AddressOf Nope
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject44_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject44_Thing: Set Self = Me: End Property
'== TObject45
Option Explicit
Public Function Object45() As String
    Object45 = "ok"
    Lpt AddressOf None
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject45_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject45_Thing: Set Self = Me: End Property
'== TObject46
Option Explicit
Public Function Object46() As String
    Object46 = "ok"
    Lpt AddressOf Left
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject46_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject46_Thing: Set Self = Me: End Property
'== TObject47
Option Explicit
Public Function Object47() As String
    Object47 = "ok"
    Dim n As Long: Lpt AddressOf n
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject47_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject47_Thing: Set Self = Me: End Property
'== TObject48
Option Explicit
Public Function Object48() As String
    Object48 = "ok"
    Dim c As New Collection: Set c = c.Count
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject48_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject48_Thing: Set Self = Me: End Property
'== TObject49
Option Explicit
Public Function Object49() As String
    Object49 = "ok"
    Dim c As New Collection: Set c.Count = c
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject49_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject49_Thing: Set Self = Me: End Property
'== TObject50
Option Explicit
Public Function Object50() As String
    Object50 = "ok"
    Dim c As Collection: c = 5
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject50_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject50_Thing: Set Self = Me: End Property
'== TObject51
Option Explicit
Public Function Object51() As String
    Object51 = "ok"
    Dim c As Collection: Let c = New Collection
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject51_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject51_Thing: Set Self = Me: End Property
'== TObject52
Option Explicit
Public Function Object52() As String
    Object52 = "ok"
    Dim t As New TObject52_Thing: t.OnlyGet = 5
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject52_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject52_Thing: Set Self = Me: End Property
'== TObject53
Option Explicit
Public Function Object53() As String
    Object53 = "ok"
    Dim t As New TObject53_Thing, x: x = t.OnlyLet
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject53_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject53_Thing: Set Self = Me: End Property
'== TObject54
Option Explicit
Public Function Object54() As String
    Object54 = "ok"
    Dim t As New TObject54_Thing: Set t.OnlyLet = t
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject54_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject54_Thing: Set Self = Me: End Property
'== TObject55
Option Explicit
Public Function Object55() As String
    Object55 = "ok"
    Dim t As New TObject55_Thing: t.OnlySet = t
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject55_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject55_Thing: Set Self = Me: End Property
'== TObject56
Option Explicit
Public Function Object56() As String
    Object56 = "ok"
    Dim t As New TObject56_Thing: t.OnlyLet = t
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject56_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject56_Thing: Set Self = Me: End Property
'== TObject57
Option Explicit
Public Function Object57() As String
    Object57 = "ok"
    Dim t As New TObject57_Thing: Set t.Value = t
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject57_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject57_Thing: Set Self = Me: End Property
'== TObject58
Option Explicit
Public Function Object58() As String
    Object58 = "ok"
    Dim t As New TObject58_Thing: t.Value = t
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject58_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject58_Thing: Set Self = Me: End Property
'== TObject59
Option Explicit
Public Function Object59() As String
    Object59 = "ok"
    Dim t As New TObject59_Thing: t.Indexed = 1
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject59_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject59_Thing: Set Self = Me: End Property
'== TObject60
Option Explicit
Public Function Object60() As String
    Object60 = "ok"
    Dim t As New TObject60_Thing: t.Indexed(1, 2) = 1
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject60_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject60_Thing: Set Self = Me: End Property
'== TObject61
Option Explicit
Public Function Object61() As String
    Object61 = "ok"
    Dim t As New TObject61_Thing: t.DoIt = 1
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject61_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject61_Thing: Set Self = Me: End Property
'== TObject62
Option Explicit
Public Function Object62() As String
    Object62 = "ok"
    Dim t As New TObject62_Thing, x: x = t.DoIt
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject62_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject62_Thing: Set Self = Me: End Property
'== TObject63
Option Explicit
Public Function Object63() As String
    Object63 = "ok"
    Dim t As New TObject63_Thing: t.Hidden2
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject63_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject63_Thing: Set Self = Me: End Property
'== TObject64
Option Explicit
Public Function Object64() As String
    Object64 = "ok"
    Dim t As New TObject64_Thing: t.hidden = 1
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject64_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject64_Thing: Set Self = Me: End Property
'== TObject65
Option Explicit
Public Function Object65() As String
    Object65 = "ok"
    Dim t As New TObject65_Thing: t.Inside
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject65_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject65_Thing: Set Self = Me: End Property
'== TObject66
Option Explicit
Public Function Object66() As String
    Object66 = "ok"
    Dim t As New TObject66_Thing: t.Two = 5
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject66_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject66_Thing: Set Self = Me: End Property
'== TObject67
Option Explicit
Public Function Object67() As String
    Object67 = "ok"
    Dim t As New TObject67_Thing: t.Two(1, 2) = 5
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject67_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject67_Thing: Set Self = Me: End Property
'== TObject68
Option Explicit
Public Function Object68() As String
    Object68 = "ok"
    Dim t As New TObject68_Thing: t.Value 5
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject68_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject68_Thing: Set Self = Me: End Property
'== TObject69
Option Explicit
Public Function Object69() As String
    Object69 = "ok"
    Dim t As New TObject69_Thing: t.Value
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject69_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject69_Thing: Set Self = Me: End Property
'== TObject70
Option Explicit
Public Function Object70() As String
    Object70 = "ok"
    Dim t As New TObject70_Thing: t.Self
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject70_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject70_Thing: Set Self = Me: End Property
'== TObject71
Option Explicit
Public Function Object71() As String
    Object71 = "ok"
    Dim t As New TObject71_Thing: t.Self.Value = 1
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject71_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject71_Thing: Set Self = Me: End Property
'== TObject72
Option Explicit
Public Function Object72() As String
    Object72 = "ok"
    Dim t As New TObject72_Thing: t.Self = t
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject72_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject72_Thing: Set Self = Me: End Property
'== TObject73
Option Explicit
Public Function Object73() As String
    Object73 = "ok"
    Dim t As New TObject73_Thing, x: x = t(1)
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject73_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject73_Thing: Set Self = Me: End Property
'== TObject74
Option Explicit
Public Function Object74() As String
    Object74 = "ok"
    Dim t As New TObject74_Thing: t(1) = 1
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject74_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject74_Thing: Set Self = Me: End Property
'== TObject75
Option Explicit
Public Function Object75() As String
    Object75 = "ok"
    Dim t As New TObject75_Thing: t!a = 1
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject75_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject75_Thing: Set Self = Me: End Property
'== TObject76
Option Explicit
Public Function Object76() As String
    Object76 = "ok"
    Dim t As New TObject76_Thing, x: x = t.Value(1)
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject76_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject76_Thing: Set Self = Me: End Property
'== TObject77
Option Explicit
Public Function Object77() As String
    Object77 = "ok"
    Dim t As New TObject77_Thing, x: x = t.Value.x
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject77_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject77_Thing: Set Self = Me: End Property
'== TObject78
Option Explicit
Public Function Object78() As String
    Object78 = "ok"
    Dim x: x = TObject78_Thing.Value
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject78_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject78_Thing: Set Self = Me: End Property
'== TObject79
Option Explicit
Public Function Object79() As String
    Object79 = "ok"
    Dim x: x = TObject79_Thing
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject79_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject79_Thing: Set Self = Me: End Property
'== TObject80
Option Explicit
Public Function Object80() As String
    Object80 = "ok"
    TObject80_Thing.DoIt
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject80_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject80_Thing: Set Self = Me: End Property
'== TObject81
Option Explicit
Public Function Object81() As String
    Object81 = "ok"
    Set TObject81_Thing = Nothing
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject81_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject81_Thing: Set Self = Me: End Property
'== TObject82
Option Explicit
Public Function Object82() As String
    Object82 = "ok"
    Dim c As Collection: Set c = New TObject82_Thing
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject82_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject82_Thing: Set Self = Me: End Property
'== TObject83
Option Explicit
Public Function Object83() As String
    Object83 = "ok"
    Dim t As TObject83_Thing: Set t = New Collection
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject83_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject83_Thing: Set Self = Me: End Property
'== TObject84
Option Explicit
Public Function Object84() As String
    Object84 = "ok"
    Dim t As New TObject84_Thing: Set t = Nothing
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject84_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject84_Thing: Set Self = Me: End Property
'== TObject85
Option Explicit
Public Function Object85() As String
    Object85 = "ok"
    Dim t As New TObject85_Thing: t.Class_Initialize
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject85_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject85_Thing: Set Self = Me: End Property
'== TObject86
Option Explicit
Public Function Object86() As String
    Object86 = "ok"
    Dim n As Long, x: Set x = n
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject86_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject86_Thing: Set Self = Me: End Property
'== TObject87
Option Explicit
Public Function Object87() As String
    Object87 = "ok"
    Dim o As Object: o = Nothing
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject87_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject87_Thing: Set Self = Me: End Property
'== TObject88
Option Explicit
Public Function Object88() As String
    Object88 = "ok"
    Dim o As Object, n As Long: n = o
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject88_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject88_Thing: Set Self = Me: End Property
'== TObject89
Option Explicit
Public Function Object89() As String
    Object89 = "ok"
    Set Object89 = Nothing
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject89_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject89_Thing: Set Self = Me: End Property
'== TObject90
Option Explicit
Public Function Object90() As String
    Object90 = "ok"
    Dim o As Object: Set o = o.x
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject90_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject90_Thing: Set Self = Me: End Property
'== TObject91
Option Explicit
Public Function Object91() As String
    Object91 = "ok"
    Dim c As Collection, t As TObject91_Thing: Set c = t
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject91_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject91_Thing: Set Self = Me: End Property
'== TObject92
Option Explicit
Public Function Object92() As String
    Object92 = "ok"
    Dim c As Collection, x: x = c = c
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject92_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject92_Thing: Set Self = Me: End Property
'== TObject93
Option Explicit
Public Function Object93() As String
    Object93 = "ok"
    Dim c As Collection, x: x = c & "a"
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject93_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject93_Thing: Set Self = Me: End Property
'== TObject94
Option Explicit
Public Function Object94() As String
    Object94 = "ok"
    Dim v: v = 5: Set v = Nothing: Set v = Empty
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject94_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject94_Thing: Set Self = Me: End Property
'== TObject95
Option Explicit
Public Function Object95() As String
    Object95 = "ok"
    Dim v: Set v = "a"
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject95_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject95_Thing: Set Self = Me: End Property
'== TObject96
Option Explicit
Public Function Object96() As String
    Object96 = "ok"
    Dim c As Collection: For c = 1 To 2: Next
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject96_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject96_Thing: Set Self = Me: End Property
'== TObject97
Option Explicit
Public Function Object97() As String
    Object97 = "ok"
    Dim t As TObject97_Thing, u As TObject97_Thing: t = u
End Function
Sub Two(a, b): End Sub
Sub Lng(a As Long): End Sub
Sub ByV(ByVal a As Long): End Sub
Sub Arr(a() As Long): End Sub
Sub Vrn(a): End Sub
Sub Col(c As Collection): End Sub
Sub Obj(o As Object): End Sub
Sub None(): End Sub
Function Add(a, b) As Long: End Function
Function Opt(Optional a, Optional b) As Long: End Function
Function Par(ParamArray a()) As Long: End Function
Sub Str(s As String): End Sub
Sub Dbl(d As Double): End Sub
Sub Lpt(ByVal p As LongPtr): End Sub
'== TObject97_Thing class
Public Value As Long
Private hidden As Long
Public Property Get OnlyGet() As Long: End Property
Public Property Let OnlyLet(ByVal v As Long): End Property
Public Property Set OnlySet(ByVal v As Object): End Property
Public Property Get Indexed(ByVal i As Long) As Long: End Property
Public Property Let Indexed(ByVal i As Long, ByVal v As Long): End Property
Public Sub DoIt(): End Sub
Public Function Two(ByVal a As Long, ByVal b As Long) As Long: End Function
Friend Sub Inside(): End Sub
Private Sub Hidden2(): End Sub
Public Property Get Self() As TObject97_Thing: Set Self = Me: End Property
