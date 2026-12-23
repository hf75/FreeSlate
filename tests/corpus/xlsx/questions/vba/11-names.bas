' Compiled one by one: every module is a program of its own, with those whose names begin with its name and "_".
' What does not compile answers with the words of Excel's message; what does, with "ok".
'== TName1
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name1() As String
    Name1 = "ok"
    x = 1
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
'== TName2
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name2() As String
    Name2 = "ok"
    Nope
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
'== TName3
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name3() As String
    Name3 = "ok"
    Nope 1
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
'== TName4
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name4() As String
    Name4 = "ok"
    Dim y: y = Nope(1)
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
'== TName5
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name5() As String
    Name5 = "ok"
    Call Nope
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
'== TName6
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name6() As String
    Name6 = "ok"
    Call Nope(1)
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
'== TName7
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name7() As String
    Name7 = "ok"
    Dim y: y = Nope.Thing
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
'== TName8
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name8() As String
    Name8 = "ok"
    Dim y: y = Nope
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
'== TName9
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name9() As String
    Name9 = "ok"
    Dim x As Nope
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
'== TName10
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name10() As String
    Name10 = "ok"
    Dim x As New Nope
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
'== TName11
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name11() As String
    Name11 = "ok"
    Dim x As VBA.Nope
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
'== TName12
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name12() As String
    Name12 = "ok"
    Dim x As Nope.Thing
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
'== TName13
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name13() As String
    Name13 = "ok"
    Dim t As Collection: t.Nope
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
'== TName14
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name14() As String
    Name14 = "ok"
    Dim x: x = VBA.Nope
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
'== TName15
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name15() As String
    Name15 = "ok"
    Dim x: x = VBA.Strings.Nope(1)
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
'== TName16
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name16() As String
    Name16 = "ok"
    Dim x: x = TName16.Nope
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
'== TName17
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name17() As String
    Name17 = "ok"
    Dim r As Rec: r.nope = 1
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
'== TName18
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name18() As String
    Name18 = "ok"
    Dim x: x = VbMsgBoxResult.vbNope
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
'== TName19
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name19() As String
    Name19 = "ok"
    Dim a As Long: a.x = 1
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
'== TName20
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name20() As String
    Name20 = "ok"
    Dim s As String, x: x = s.Length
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
'== TName21
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name21() As String
    Name21 = "ok"
    Dim x: x = Len("a").x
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
'== TName22
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name22() As String
    Name22 = "ok"
    Dim x: x = TName22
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
'== TName23
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name23() As String
    Name23 = "ok"
    Dim x: x = VBA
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
'== TName24
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name24() As String
    Name24 = "ok"
    Dim x: x = Rec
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
'== TName25
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name25() As String
    Name25 = "ok"
    Dim x: x = VbMsgBoxResult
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
'== TName26
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name26() As String
    Name26 = "ok"
    Dim x: x = Collection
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
'== TName27
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name27() As String
    Name27 = "ok"
    Dim x: x = None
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
'== TName28
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name28() As String
    Name28 = "ok"
    Dim x: x = None()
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
'== TName29
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name29() As String
    Name29 = "ok"
    None = 5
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
'== TName30
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name30() As String
    Name30 = "ok"
    Add = 5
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
'== TName31
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name31() As String
    Name31 = "ok"
    Add(1, 2) = 5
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
'== TName32
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name32() As String
    Name32 = "ok"
    Cst = 5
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
'== TName33
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name33() As String
    Name33 = "ok"
    vbCr = "x"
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
'== TName34
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name34() As String
    Name34 = "ok"
    vbYes = 5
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
'== TName35
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name35() As String
    Name35 = "ok"
    Dim c As New Collection: c.Count = 5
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
'== TName36
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name36() As String
    Name36 = "ok"
    Set Me = Nothing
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
'== TName37
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name37() As String
    Name37 = "ok"
    Dim x: x = Me.Name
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
'== TName38
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name38() As String
    Name38 = "ok"
    Dim x: x.Nope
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
'== TName39
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name39() As String
    Name39 = "ok"
    Dim a: Dim a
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
'== TName40
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name40() As String
    Name40 = "ok"
    Dim a, b, A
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
'== TName41
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name41() As String
    Name41 = "ok"
    Dim Name41: Name41 = 1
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
'== TName42
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name42() As String
    Name42 = "ok"
    Dim x: x = Helpers.Nope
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
'== TName43
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name43() As String
    Name43 = "ok"
    Dim x: x = Debug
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
'== TName44
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name44() As String
    Name44 = "ok"
    Debug = 5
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
'== TName45
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name45() As String
    Name45 = "ok"
    Debug.Nope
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
'== TName46
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name46() As String
    Name46 = "ok"
    Debug.Print = 5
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
'== TName47
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name47() As String
    Name47 = "ok"
    Dim x: x = Err.Nope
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
'== TName48
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name48() As String
    Name48 = "ok"
    Err.Number = 5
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
'== TName49
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name49() As String
    Name49 = "ok"
    Dim x: x = VBA.Collection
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
'== TName50
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name50() As String
    Name50 = "ok"
    Dim x: x = VBA.VbMsgBoxResult.vbYes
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
'== TName51
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name51() As String
    Name51 = "ok"
    Dim x: x = stdole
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
'== TName52
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name52() As String
    Name52 = "ok"
    Name52 = Name52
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
'== TName53
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name53() As String
    Name53 = "ok"
    Dim x As TName53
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
'== TName54
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name54() As String
    Name54 = "ok"
    Dim x As VBA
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
'== TName55
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name55() As String
    Name55 = "ok"
    Dim x As VbMsgBoxResult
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
'== TName56
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name56() As String
    Name56 = "ok"
    Dim x As Rec: x = 5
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
'== TName57
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name57() As String
    Name57 = "ok"
    Dim None: None = 1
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
'== TName58
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name58() As String
    Name58 = "ok"
    None.x = 1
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
'== TName59
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name59() As String
    Name59 = "ok"
    Add(1, 2).x = 1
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
'== TName60
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name60() As String
    Name60 = "ok"
    Dim x: x = Cst.y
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
'== TName61
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name61() As String
    Name61 = "ok"
    Dim x As Strings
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
'== TName62
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name62() As String
    Name62 = "ok"
    Dim x: x = Strings.Left("abc", 1)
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
'== TName63
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name63() As String
    Name63 = "ok"
    Dim x: x = ErrObject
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
'== TName64
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name64() As String
    Name64 = "ok"
    Dim x As ErrObject: Set x = Err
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
'== TName65
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name65() As String
    Name65 = "ok"
    Dim x: x = Left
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
'== TName66
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name66() As String
    Name66 = "ok"
    Dim x: x = Left$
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
'== TName67
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name67() As String
    Name67 = "ok"
    Dim x: x = Now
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
'== TName68
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name68() As String
    Name68 = "ok"
    Dim x: x = Now()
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
'== TName69
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name69() As String
    Name69 = "ok"
    Now = 5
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
'== TName70
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name70() As String
    Name70 = "ok"
    Beep = 1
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
'== TName71
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name71() As String
    Name71 = "ok"
    Dim x: x = Beep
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
'== TName72
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Const Cst = 1
Public Function Name72() As String
    Name72 = "ok"
    Dim x: x = [a1]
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
'== TTwice1
Option Explicit
Public Function Twice1() As String
    Twice1 = "ok"
End Function
Sub F(): End Sub
Sub F(): End Sub
'== TTwice2
Option Explicit
Public Function Twice2() As String
    Twice2 = "ok"
    F
End Function
Sub F(): End Sub
Sub F(): End Sub
'== TTwice3
Option Explicit
Dim a
Dim a
Public Function Twice3() As String
    Twice3 = "ok"
End Function
'== TTwice4
Option Explicit
Dim a
Dim a
Public Function Twice4() As String
    Twice4 = "ok"
    Dim x: x = a
End Function
'== TTwice5
Option Explicit
Dim F
Public Function Twice5() As String
    Twice5 = "ok"
End Function
Sub F(): End Sub
'== TTwice6
Option Explicit
Dim F
Public Function Twice6() As String
    Twice6 = "ok"
    Dim x: x = F
End Function
Sub F(): End Sub
'== TTwice7
Option Explicit
Const a = 1
Dim a
Public Function Twice7() As String
    Twice7 = "ok"
End Function
'== TTwice8
Option Explicit
Type R
a As Long
End Type
Enum R
b
End Enum
Public Function Twice8() As String
    Twice8 = "ok"
End Function
'== TTwice9
Option Explicit
Type R
a As Long
End Type
Enum R
b
End Enum
Public Function Twice9() As String
    Twice9 = "ok"
    Dim x As R
End Function
'== TTwice10
Option Explicit
Enum R
b
End Enum
Enum S
b
End Enum
Public Function Twice10() As String
    Twice10 = "ok"
    Dim x: x = b
End Function
'== TTwice11
Option Explicit
Enum R
b
End Enum
Enum S
b
End Enum
Public Function Twice11() As String
    Twice11 = "ok"
    Dim x: x = R.b
End Function
'== TTwice12
Option Explicit
Enum R
b
End Enum
Dim b
Public Function Twice12() As String
    Twice12 = "ok"
    Dim x: x = b
End Function
'== TTwice13
Option Explicit
Enum R
b
b
End Enum
Public Function Twice13() As String
    Twice13 = "ok"
End Function
'== TTwice14
Option Explicit
Type R
b As Long
b As Long
End Type
Public Function Twice14() As String
    Twice14 = "ok"
End Function
'== TTwice15
Option Explicit
Public Function Twice15() As String
    Twice15 = "ok"
    Dim x: x = TTwice15_One.F(1) + F(1)
End Function
'== TTwice15_One
Public Function F(a): End Function
'== TTwice15_Two
Public Function F(a): End Function
'== TTwice16
Option Explicit
Public Function Twice16() As String
    Twice16 = "ok"
    Dim x: x = TTwice16_One.F(1)
End Function
'== TTwice16_One
Public Function F(a): End Function
'== TTwice16_Two
Public Function F(a): End Function
'== TTwice17
Option Explicit
Public Function Twice17() As String
    Twice17 = "ok"
    Dim x: x = F(1)
End Function
Private Function F(a): End Function
'== TTwice17_One
Public Function F(a): End Function
'== TTwice18
Option Explicit
Public Function Twice18() As String
    Twice18 = "ok"
End Function
Sub F(a, a): End Sub
'== TTwice19
Option Explicit
Public Function Twice19() As String
    Twice19 = "ok"
End Function
Sub F(a): Dim a: End Sub
'== TTwice20
Option Explicit
Public Function Twice20() As String
    Twice20 = "ok"
End Function
Function F(): Dim F: End Function
'== TTwice21
Option Explicit
Public Function Twice21() As String
    Twice21 = "ok"
End Function
Function F(F): End Function
'== TTwice22
Option Explicit
Public Function Twice22() As String
    Twice22 = "ok"
End Function
Sub F(): Dim F: End Sub
'== TTwice23
Option Explicit
Public Function Twice23() As String
    Twice23 = "ok"
End Function
Sub F(): Const a = 1: Dim a: End Sub
'== TTwice24
Option Explicit
Public Function Twice24() As String
    Twice24 = "ok"
End Function
Sub F(): Dim a: a: End Sub
Sub a(): End Sub
'== TTwice25
Option Explicit
Dim a, A As Long
Public Function Twice25() As String
    Twice25 = "ok"
End Function
'== TTwice26
Option Explicit
Const R = 1
Type R
a As Long
End Type
Public Function Twice26() As String
    Twice26 = "ok"
End Function
'== TTwice27
Option Explicit
Const R = 1
Type R
a As Long
End Type
Public Function Twice27() As String
    Twice27 = "ok"
    Dim x As R: x.a = R
End Function
'== TTwice28
Option Explicit
Public Function Twice28() As String
    Twice28 = "ok"
    Dim x: x = F(1)
End Function
'== TTwice28_One
Private Function F(a): End Function
'== TTwice29
Option Explicit
Public Function Twice29() As String
    Twice29 = "ok"
    Dim x: x = TTwice29_One.F(1)
End Function
'== TTwice29_One
Private Function F(a): End Function
'== TTwice30
Option Explicit
Public Function Twice30() As String
    Twice30 = "ok"
    Dim x: x = TTwice30_One
End Function
'== TTwice30_One
Public Function F(a): End Function
'== TTwice31
Option Explicit
Public Function Twice31() As String
    Twice31 = "ok"
    TTwice31_One
End Function
'== TTwice31_One
Public Function F(a): End Function
'== TTwice32
Option Explicit
Public Function Twice32() As String
    Twice32 = "ok"
    Dim x: x = V
End Function
'== TTwice32_One
Public V
'== TTwice32_Two
Public V
'== TTwice33
Option Explicit
Public Function Twice33() As String
    Twice33 = "ok"
    Dim x As R
End Function
'== TTwice33_One
Public Type R
a As Long
End Type
'== TTwice33_Two
Public Type R
a As Long
End Type
'== TTwice34
Option Explicit
Public Function Twice34() As String
    Twice34 = "ok"
    Dim x As TTwice34_One.R: x.a = 1
End Function
'== TTwice34_One
Public Type R
a As Long
End Type
'== TTwice34_Two
Public Type R
a As Long
End Type
'== TTwice35
Option Explicit
Public Function Twice35() As String
    Twice35 = "ok"
End Function
Property Get P(): End Property
Property Get P(): End Property
'== TTwice36
Option Explicit
Public Function Twice36() As String
    Twice36 = "ok"
End Function
Property Get P(): End Property
Sub P(): End Sub
