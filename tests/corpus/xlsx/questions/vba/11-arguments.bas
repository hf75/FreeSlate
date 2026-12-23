' Compiled one by one: every module is a program of its own, with those whose names begin with its name and "_".
' What does not compile answers with the words of Excel's message; what does, with "ok".
'== TArgument1
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument1() As String
    Argument1 = "ok"
    Two 1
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument2
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument2() As String
    Argument2 = "ok"
    Two 1, 2, 3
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument3
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument3() As String
    Argument3 = "ok"
    Two , 1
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument4
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument4() As String
    Argument4 = "ok"
    Two 1,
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument5
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument5() As String
    Argument5 = "ok"
    Two a:=1, c:=2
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument6
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument6() As String
    Argument6 = "ok"
    Two a:=1, a:=2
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument7
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument7() As String
    Argument7 = "ok"
    Two 1, a:=2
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument8
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument8() As String
    Argument8 = "ok"
    Two a:=1, 2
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument9
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument9() As String
    Argument9 = "ok"
    Two b:=1, a:=2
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument10
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument10() As String
    Argument10 = "ok"
    Dim i As Integer: Lng i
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument11
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument11() As String
    Argument11 = "ok"
    Dim i As Integer: Lng (i)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument12
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument12() As String
    Argument12 = "ok"
    Dim v: Lng v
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument13
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument13() As String
    Argument13 = "ok"
    Dim v: Str v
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument14
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument14() As String
    Argument14 = "ok"
    Dim i As Long: Vrn i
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument15
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument15() As String
    Argument15 = "ok"
    Dim o As Object: Col o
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument16
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument16() As String
    Argument16 = "ok"
    Dim v: Col v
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument17
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument17() As String
    Argument17 = "ok"
    Dim c As Collection: Obj c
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument18
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument18() As String
    Argument18 = "ok"
    Obj New Collection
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument19
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument19() As String
    Argument19 = "ok"
    Dim a(3) As Long: Lng a(1)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument20
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument20() As String
    Argument20 = "ok"
    Dim a(3) As Integer: Lng a(1)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument21
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument21() As String
    Argument21 = "ok"
    Dim i As Integer: Lng i + 1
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument22
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument22() As String
    Argument22 = "ok"
    Lng 5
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument23
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument23() As String
    Argument23 = "ok"
    Dim e As VbMsgBoxResult: Lng e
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument24
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument24() As String
    Argument24 = "ok"
    ByV "abc"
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument25
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument25() As String
    Argument25 = "ok"
    Lng "abc"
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument26
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument26() As String
    Argument26 = "ok"
    Dim a(3) As Long: ByV a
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument27
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument27() As String
    Argument27 = "ok"
    Dim a(3) As Long: Lng a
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument28
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument28() As String
    Argument28 = "ok"
    Dim x As Long: Arr x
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument29
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument29() As String
    Argument29 = "ok"
    Dim a(3) As Integer: Arr a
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument30
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument30() As String
    Argument30 = "ok"
    Dim v: Arr v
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument31
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument31() As String
    Argument31 = "ok"
    Dim a(3) As Long: Vrn a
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument32
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument32() As String
    Argument32 = "ok"
    Arr Array(1)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument33
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument33() As String
    Argument33 = "ok"
    Dim r As Rec: Vrn r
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument34
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument34() As String
    Argument34 = "ok"
    Dim r As Rec: RecSub r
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument35
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument35() As String
    Argument35 = "ok"
    Dim r As Other: RecSub r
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument36
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument36() As String
    Argument36 = "ok"
    Dim r As Rec, x: x = r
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument37
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument37() As String
    Argument37 = "ok"
    Dim r As Rec, s As Other: r = s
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument38
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument38() As String
    Argument38 = "ok"
    Dim r As Rec, s As Rec: If r = s Then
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument39
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument39() As String
    Argument39 = "ok"
    Dim r As Rec, x: x = r + 1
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument40
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument40() As String
    Argument40 = "ok"
    Dim r As Rec, x: x = Len(r)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument41
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument41() As String
    Argument41 = "ok"
    Dim r As Rec: Lng r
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument42
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument42() As String
    Argument42 = "ok"
    Dim r As Rec: Debug.Print r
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument43
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument43() As String
    Argument43 = "ok"
    Dim r As Rec: Set r = Nothing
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument44
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument44() As String
    Argument44 = "ok"
    Dim r As Rec: r = Nothing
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument45
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument45() As String
    Argument45 = "ok"
    Dim x: x = Left("a")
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument46
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument46() As String
    Argument46 = "ok"
    Dim x: x = Left("a", 1, 2)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument47
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument47() As String
    Argument47 = "ok"
    Dim x: x = Left(String:="a", Length:=1)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument48
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument48() As String
    Argument48 = "ok"
    Dim x: x = Left(Str:="a", Length:=1)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument49
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument49() As String
    Argument49 = "ok"
    Dim x: x = Par(a:=1)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument50
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument50() As String
    Argument50 = "ok"
    Dim x: x = Par()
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument51
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument51() As String
    Argument51 = "ok"
    Two ByVal 1, 2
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument52
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument52() As String
    Argument52 = "ok"
    ByV ByVal 1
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument53
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument53() As String
    Argument53 = "ok"
    None ()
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument54
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument54() As String
    Argument54 = "ok"
    None 1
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument55
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument55() As String
    Argument55 = "ok"
    Call None(1)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument56
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument56() As String
    Argument56 = "ok"
    Call None()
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument57
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument57() As String
    Argument57 = "ok"
    Call Two 1, 2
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument58
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument58() As String
    Argument58 = "ok"
    Call Two(1), 2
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument59
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument59() As String
    Argument59 = "ok"
    Two (1, 2)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument60
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument60() As String
    Argument60 = "ok"
    Two (1), 2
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument61
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument61() As String
    Argument61 = "ok"
    Two (1), (2)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument62
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument62() As String
    Argument62 = "ok"
    Dim x: x = Two(1, 2)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument63
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument63() As String
    Argument63 = "ok"
    Dim x: x = MsgBox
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument64
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument64() As String
    Argument64 = "ok"
    Dim x: x = Add(1)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument65
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument65() As String
    Argument65 = "ok"
    Dim x: x = Add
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument66
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument66() As String
    Argument66 = "ok"
    Dim x: x = Opt(, 2)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument67
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument67() As String
    Argument67 = "ok"
    Dim x: x = Opt(1,)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument68
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument68() As String
    Argument68 = "ok"
    Dim x: x = Opt()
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument69
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument69() As String
    Argument69 = "ok"
    Dim x: x = Opt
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument70
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument70() As String
    Argument70 = "ok"
    Dim x: x = Opt(1, 2, 3)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument71
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument71() As String
    Argument71 = "ok"
    Add 1, 2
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument72
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument72() As String
    Argument72 = "ok"
    Add 1, 2, 3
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument73
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument73() As String
    Argument73 = "ok"
    Add(1, 2)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument74
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument74() As String
    Argument74 = "ok"
    Dim x: x = Add 1, 2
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument75
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument75() As String
    Argument75 = "ok"
    Dim x: x = Add(a:=1, b:=2)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument76
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument76() As String
    Argument76 = "ok"
    Dim c As Collection: Lng c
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument77
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument77() As String
    Argument77 = "ok"
    Dim c As Collection: ByV c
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument78
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument78() As String
    Argument78 = "ok"
    Lng Nothing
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument79
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument79() As String
    Argument79 = "ok"
    ByV Nothing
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument80
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument80() As String
    Argument80 = "ok"
    Col Nothing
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument81
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument81() As String
    Argument81 = "ok"
    Obj Nothing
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument82
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument82() As String
    Argument82 = "ok"
    Vrn Nothing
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument83
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument83() As String
    Argument83 = "ok"
    Obj 5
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument84
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument84() As String
    Argument84 = "ok"
    Col 5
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument85
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument85() As String
    Argument85 = "ok"
    Dim s As String: Lng s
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument86
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument86() As String
    Argument86 = "ok"
    Dim c As New Collection: c.Add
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument87
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument87() As String
    Argument87 = "ok"
    Dim c As New Collection: c.Add 1, 2, 3, 4, 5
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument88
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument88() As String
    Argument88 = "ok"
    Dim c As New Collection: c.Add Item:=1, Nope:=2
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument89
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument89() As String
    Argument89 = "ok"
    Dim c As New Collection, x: x = c.Add(1)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument90
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument90() As String
    Argument90 = "ok"
    Dim c As New Collection, x: x = c.Item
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument91
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument91() As String
    Argument91 = "ok"
    Dim c As New Collection, x: x = c.Count(1)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument92
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument92() As String
    Argument92 = "ok"
    Dim c As New Collection: c.Item(1) = 5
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument93
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument93() As String
    Argument93 = "ok"
    Dim c As New Collection: c(1) = 5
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument94
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument94() As String
    Argument94 = "ok"
    Dim c As New Collection: c.Add = 5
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument95
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument95() As String
    Argument95 = "ok"
    Dim d As Single: Dbl d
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument96
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument96() As String
    Argument96 = "ok"
    Dim b As Byte: Lng b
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument97
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument97() As String
    Argument97 = "ok"
    Dim c As Currency: Dbl c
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument98
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument98() As String
    Argument98 = "ok"
    Dim l As LongLong: Lng l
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument99
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument99() As String
    Argument99 = "ok"
    Dim l As LongPtr, m As LongLong: m = l: LLg l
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument100
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument100() As String
    Argument100 = "ok"
    Dim s As String * 5: Str s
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument101
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument101() As String
    Argument101 = "ok"
    Dim b As Boolean: Lng b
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument102
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument102() As String
    Argument102 = "ok"
    Dim d As Date: Dbl d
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument103
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument103() As String
    Argument103 = "ok"
    Two Nope:=1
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument104
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument104() As String
    Argument104 = "ok"
    Two 1 2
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument105
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument105() As String
    Argument105 = "ok"
    Two(1, 2)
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument106
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument106() As String
    Argument106 = "ok"
    Lng ,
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument107
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument107() As String
    Argument107 = "ok"
    Dim x: x = Add(1, 2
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument108
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument108() As String
    Argument108 = "ok"
    Dim x: x = Add 1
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument109
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument109() As String
    Argument109 = "ok"
    ByV a:=ByVal 5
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
'== TArgument110
Option Explicit
Private Type Rec
    a As Long
    s As String
    list(2) As Long
End Type
Private Type Other
    a As Long
End Type
Public Function Argument110() As String
    Argument110 = "ok"
    MsgBox Prompt:="", 5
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
Private Sub RecSub(r As Rec): End Sub
Sub LLg(a As LongLong): End Sub
