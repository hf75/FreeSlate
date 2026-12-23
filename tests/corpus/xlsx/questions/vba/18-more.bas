' What is left: TypeOf, With and Not with every kind of value, members of enumerations beyond Long, static variables of objects, long loops.
'== Questions
Option Explicit
Private Enum Big
    bigLast = 2147483647
    bigNext
    bigSmall = -2147483647 - 1
    bigAfter
End Enum

Private Type Rec
    a As Long
    s As String
    v As Variant
End Type

Public Function Type_Of() As String
    Dim v As Variant, o As Object, c As Collection, a(2) As Long, x As Variant, i As Long
    For i = 1 To 12
        Err.Clear
        On Error Resume Next
        Select Case i
            Case 1: v = Empty
            Case 2: v = 5
            Case 3: v = Null
            Case 4: Set v = Nothing
            Case 5: v = a
            Case 6: v = "a"
            Case 7: v = CVErr(5)
            Case 8: Set v = New Collection
            Case 9: Set v = Err
            Case 10: v = True
            Case 11: v = #1/1/2000#
            Case 12: v = Array(New Collection)
        End Select
        x = "-": x = TypeOf v Is Collection: P x
        x = "-": x = TypeOf v Is Object: P x
        x = "-": x = TypeOf v Is ErrObject: P x
    Next
    x = "-": x = TypeOf o Is Collection: P x
    x = "-": x = TypeOf c Is Collection: P x
    Set o = New Collection
    x = "-": x = TypeOf o Is Collection: P x
    x = "-": x = TypeOf o Is ErrObject: P x
    x = "-": x = TypeOf o Is IUnknown: P x
    x = "-": x = TypeOf Err Is ErrObject: P x
    Type_Of = Done()
End Function

Public Function With_Values() As String
    Dim v As Variant, a(2) As Long, x As Variant, i As Long, o As Object, c As Collection
    On Error Resume Next
    For i = 1 To 8
        Select Case i
            Case 1: v = Empty
            Case 2: v = 5
            Case 3: v = Null
            Case 4: Set v = Nothing
            Case 5: v = a
            Case 6: v = "a"
            Case 7: v = CVErr(5)
            Case 8: v = Array(1)
        End Select
        x = "-"
        With v
            P Err.Number: Err.Clear
            x = .Nope
            P x
            .Nope = 5
            P Err.Number: Err.Clear
            .Nope
            P Err.Number: Err.Clear
        End With
        P Err.Number: Err.Clear
    Next
    With o
        P Err.Number: Err.Clear
        x = .Nope
        P x
    End With
    With c
        P Err.Number: Err.Clear
        x = .Count
        P x
    End With
    With_Values = Done()
End Function

Public Function Not_Array() As String
    Dim a() As Long, b() As String, c() As Variant, d(3) As Long, e() As Rec, v As Variant, g() As Collection, h() As Byte
    On Error Resume Next
    P Not a: P Not b: P Not c: P Not g: P Not h: P Not e
    P Not Not a: P Not Not b: P Not Not c
    P TypeName(Not a): P TypeName(Not Not a)
    ReDim a(3): ReDim b(3): ReDim c(3): ReDim e(3)
    P -1 = (Not a): P -1 = (Not b): P -1 = (Not c): P -1 = (Not d): P -1 = (Not e)
    P 0 = (Not Not a): P 0 = (Not Not d)
    P TypeName(Not a): P TypeName(Not d): P TypeName(Not c)
    If Not a Then P 1 Else P 2
    If Not Not a Then P 1 Else P 2
    Erase a
    P Not a
    If Not a Then P 1 Else P 2
    If Not Not a Then P 1 Else P 2
    If (Not a) = -1 Then P 1 Else P 2
    Erase d
    P -1 = (Not d)
    v = a
    P Not v
    ReDim a(1)
    v = a
    P Not v
    c = Array()
    P -1 = (Not c)
    c = Array(1, 2)
    P -1 = (Not c)
    b = Split("")
    P -1 = (Not b)
    Not_Array = Done()
End Function

Public Function Big_Enum() As String
    On Error Resume Next
    P bigLast: P bigNext: P bigSmall: P bigAfter
    P TypeName(bigNext)
    Big_Enum = Done()
End Function

Public Function Counted() As Long
    Static n As Long
    n = n + 1
    Counted = n
End Function

Public Function Static_Vars() As String
    Dim a As Keeper, b As Keeper, i As Long
    Set a = New Keeper: Set b = New Keeper
    For i = 1 To 3: P a.NextOne: Next
    P b.NextOne
    P a.NextOne: P b.NextOne
    P Counted(): P Counted()
    Set a = New Keeper
    P a.NextOne
    P a.Other: P a.Other
    P b.Fixed: P b.Fixed
    P a.Fixed
    Static_Vars = Done()
End Function

Public Function Long_Loops() As String
    Dim i As Long, x As Double, b As Byte, n As Integer, s As Single, d As Date, c As Currency, l As LongLong, v As Variant
    On Error Resume Next
    For i = 1 To 200000: x = x + i * 0.5: Next
    P x: P i
    For b = 250 To 255: Next
    P Err.Number: P b: Err.Clear
    For b = 5 To 0 Step -1: Next
    P Err.Number: P b: Err.Clear
    For n = 32760 To 32767: Next
    P Err.Number: P n: Err.Clear
    For s = 0 To 1 Step 0.1: Next
    P s
    For d = #1/1/2000# To #1/3/2000# Step 0.5: Next
    P d
    For c = 0 To 1 Step 0.3: Next
    P c
    For l = 1 To 3: Next
    P l
    For v = 1 To 3: Next
    P v
    For v = "1" To "3": Next
    P v
    For v = 1 To 3 Step 0.5: Next
    P v
    For v = CByte(250) To 255: Next
    P v
    For v = 32766 To 32767: Next
    P v
    For v = 2147483646 To 2147483647: Next
    P v
    Long_Loops = Done()
End Function

Public Function Records_Copied() As String
    Dim a As Rec, b As Rec, c() As Rec, d() As Rec, v As Variant
    On Error Resume Next
    a.a = 1: a.s = "x": a.v = Array(1, 2)
    b = a: b.a = 2: b.v(0) = 9
    P a.a: P a.v(0): P b.v(0)
    ReDim c(2): c(1) = a: d = c: d(1).a = 7: d(1).v(1) = 8
    P c(1).a: P c(1).v(1): P d(1).a: P d(1).v(1): P UBound(d)
    ReDim Preserve d(4): P d(1).s: P d(4).a: P IsEmpty(d(4).v)
    Erase c: P d(1).s: P UBound(c)
    b = d(1): P b.a: b = d(9): P b.a
    With d(1): .a = 5: .s = .s & "y": End With
    P d(1).a: P d(1).s
    Records_Copied = Done()
End Function
'== Keeper class
Private held As Long
Public Function NextOne() As Long
    Static n As Long
    n = n + 1
    NextOne = n
End Function
Public Static Function Other() As Long
    Dim n As Long
    n = n + 10
    Other = n
End Function
Public Function Fixed() As String
    Static s As String * 3, a(2) As Long
    a(1) = a(1) + 1
    Fixed = s & a(1)
    s = "abcd"
End Function
