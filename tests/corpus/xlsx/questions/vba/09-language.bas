' Statements: loops, choices, errors and where they go on, calls, arrays, types, constants, the order in which things are worked out.
'== Questions
Option Explicit
Private trail As String
Private counter As Long
Private many(2) As Long
Public Const Whole = 5
Private Const Text1 = "abc" & "def", Sum1 = 1 + 2 * 3, Quot1 = 7 / 2, Neg1 = -Whole, Big1 = 100000, Cur1 As Currency = 1.23456, Byte1 As Byte = 200, Dat1 = #1/2/2003#, Log1 = 5 > 3, Pow1 = 2 ^ 10, Mod1 = -7 Mod 3, Int1 = -7 \ 2, Str1 As String = 5, Len1 = "a" & 5

Private Type Inner
    a As Long
    b As String
End Type
Private Type Outer
    n As Integer
    i As Inner
    f As String * 4
    v As Variant
    l(1 To 3) As Long
    d() As Double
End Type
Private Type Bytes4
    b(3) As Byte
End Type
Private Type Long1
    l As Long
End Type
Private Type Mixed
    b As Byte
    l As Long
    i As Integer
    d As Double
End Type
Private Enum Color
    Red
    Green = 5
    Blue
    Low = -1
    Mask = &HFF
End Enum

Private Function T(ByVal s As String, Optional ByVal v As Variant = 1) As Variant
    trail = trail & s & " "
    T = v
End Function
Private Function Bad(Optional ByVal s As String) As Long
    trail = trail & s & "! "
    Err.Raise 1000
End Function
Private Function BadV(Optional ByVal s As String) As Variant
    trail = trail & s & "! "
    Err.Raise 1000
End Function
Private Function Went() As String
    Went = "$" & trail & "/" & Err.Number
    trail = ""
    Err.Clear
End Function
Private Function One(ByVal r As Variant) As String
    If Err.Number <> 0 Then
        One = "E" & Err.Number
        Err.Clear
    ElseIf IsNull(r) Then
        One = "N"
    Else
        One = IIf(r, "1", "0")
    End If
End Function

' ---- Comparisons of declared variables, and of declared ones with Variants
Public Function Cmp_Declared() As String
    Dim s As Single, d As Double, c As Currency, t1 As Date, z As String, b As Boolean, y As Byte, i As Integer, l As Long, q As LongLong, v As Variant, r As Variant
    On Error Resume Next
    s = 0.1: d = 0.1
    P s = d: P s < d: P s > d: P d = s: P d < s: P d > s
    v = s: P v = d: P d = v: P v > d
    v = d: P v = s: P s = v: P s > v
    c = 1.2345: d = 1.23451
    P c = d: P c < d: P d > c: P d = c
    v = c: P v = d: P d = v: P v < d
    v = d: P v = c: P c = v: P c < v
    s = 1.2345
    P c = s: P s = c: P c > s: P c < s
    v = s: P c = v: P v = c
    b = True: y = 255
    P b = y: P y = b: P b < y: P b > y
    y = 200
    P b < y: P b > y: P y > b: P y < b
    v = b: P v = y: P v < y: P v > y
    v = y: P v = b: P v < b: P v > b
    c = 36527.5: t1 = 36527.50001
    P c = t1: P t1 = c: P t1 > c
    v = c: P v = t1: P t1 = v
    s = 36527.5
    P s = t1: P t1 = s: P t1 > s
    q = 9007199254740993^: d = 9007199254740992#
    P q = d: P d = q: P q > d
    v = q: P v = d: P v > d
    l = 16777217: s = 16777216
    P l = s: P s = l: P l > s
    v = l: P v = s: P v > s
    i = 5: v = CDec("5,1")
    P i = v: P i < v: P v > i
    v = CDec("0,1"): d = 0.1: s = 0.1: c = 0.1
    P v = d: P v = s: P v = c: P d = v: P s = v
    r = Empty: r = (1.5 = "1,5"): P r
    r = Empty: r = ("1,5" > 1): P r
    Cmp_Declared = Done()
End Function
Private Function Pair(ByVal z As String, v As Variant) As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = (z = v): Pair = Pair & One(r)
    r = Empty: r = (z < v): Pair = Pair & One(r)
    r = Empty: r = (z > v): Pair = Pair & One(r)
    r = Empty: r = (v = z): Pair = Pair & One(r)
    r = Empty: r = (v < z): Pair = Pair & One(r)
    r = Empty: r = (v >= z): Pair = Pair & One(r)
End Function
Public Function Cmp_TextVariant() As String
    Dim z As Variant, v As Variant, s As String
    For Each z In Array("01", "10", "abc", "", "1,5", "True", "Wahr", "1E400", "02.01.2000", "-1", "1", "1,00")
        s = s & z & ":"
        For Each v In Array(1, 9&, 1.5, 1.5!, 1@, CDec(1), CByte(1), 1^, True, #1/2/2000#, Empty, Null, "1", "abc", CVErr(2007))
            s = s & " | " & Pair(z, v)
        Next
        s = s & vbLf
    Next
    Cmp_TextVariant = s
End Function
Private Function Six(ByVal a As Variant, ByVal b As Variant, ByVal how As Long) As String
    Dim i As Integer, l As Long, d As Double, s As Single, c As Currency, y As Byte, q As LongLong, b1 As Boolean, t1 As Date, r As Variant
    On Error Resume Next
    i = a: l = a: d = a: s = a: c = a: y = a: q = a: b1 = a: t1 = a
    Err.Clear
    r = Empty
    Select Case how
        Case 0: r = (i = b): Six = Six & One(r): r = Empty: r = (i < b): Six = Six & One(r): r = Empty: r = (b > i): Six = Six & One(r)
        Case 1: r = (l = b): Six = Six & One(r): r = Empty: r = (l < b): Six = Six & One(r): r = Empty: r = (b > l): Six = Six & One(r)
        Case 2: r = (d = b): Six = Six & One(r): r = Empty: r = (d < b): Six = Six & One(r): r = Empty: r = (b > d): Six = Six & One(r)
        Case 3: r = (s = b): Six = Six & One(r): r = Empty: r = (s < b): Six = Six & One(r): r = Empty: r = (b > s): Six = Six & One(r)
        Case 4: r = (c = b): Six = Six & One(r): r = Empty: r = (c < b): Six = Six & One(r): r = Empty: r = (b > c): Six = Six & One(r)
        Case 5: r = (y = b): Six = Six & One(r): r = Empty: r = (y < b): Six = Six & One(r): r = Empty: r = (b > y): Six = Six & One(r)
        Case 6: r = (q = b): Six = Six & One(r): r = Empty: r = (q < b): Six = Six & One(r): r = Empty: r = (b > q): Six = Six & One(r)
        Case 7: r = (b1 = b): Six = Six & One(r): r = Empty: r = (b1 < b): Six = Six & One(r): r = Empty: r = (b > b1): Six = Six & One(r)
        Case 8: r = (t1 = b): Six = Six & One(r): r = Empty: r = (t1 < b): Six = Six & One(r): r = Empty: r = (b > t1): Six = Six & One(r)
    End Select
End Function
Public Function Cmp_NumberVariantText() As String
    Dim z As Variant, how As Long, s As String
    For Each z In Array("01", "10", "abc", "", "1,5", "True", "Wahr", "1E400", "02.01.2000", "-1", "1", "255", "&H1", Empty, Null)
        s = s & z & ":"
        For how = 0 To 8
            s = s & " | " & Six(1, z, how)
        Next
        s = s & vbLf
    Next
    Cmp_NumberVariantText = s
End Function

' ---- For
Public Function For_Variants() As String
    Dim v As Variant, n As Long
    On Error Resume Next
    For v = 1 To 3: n = n + 1: Next: P v: P n: n = 0
    For v = 1 To 2.5: n = n + 1: Next: P v: P n: n = 0
    For v = 1 To 3 Step 0.5: n = n + 1: Next: P v: P n: n = 0
    For v = CByte(250) To 254: n = n + 1: Next: P v: P n: n = 0
    For v = CByte(250) To CByte(255): n = n + 1: Next: P v: P n: n = 0
    For v = 32766 To 32767: n = n + 1: Next: P v: P n: n = 0
    For v = "1" To "3": n = n + 1: If n > 9 Then Exit For
    Next: P v: P n: n = 0
    For v = "1" To 3: n = n + 1: If n > 9 Then Exit For
    Next: P v: P n: n = 0
    For v = 1 To "3": n = n + 1: If n > 9 Then Exit For
    Next: P v: P n: n = 0
    For v = #1/1/2000# To #1/3/2000#: n = n + 1: Next: P v: P n: n = 0
    For v = 1@ To 3: n = n + 1: Next: P v: P n: n = 0
    For v = CDec(1) To 2: n = n + 1: Next: P v: P n: n = 0
    For v = True To 3: n = n + 1: Next: P v: P n: n = 0
    For v = Empty To 2: n = n + 1: Next: P v: P n: n = 0
    For v = 1! To 2: n = n + 1: Next: P v: P n: n = 0
    For v = 1 To 2&: n = n + 1: Next: P v: P n: n = 0
    For v = 1 To 3 Step 1&: n = n + 1: Next: P v: P n: n = 0
    For v = 3 To 1: n = n + 1: Next: P v: P n: n = 0
    For v = 1 To 1: n = n + 1: Next: P v: P n: n = 0
    For v = 1 To 3 Step 0: n = n + 1: If n > 9 Then Exit For
    Next: P v: P n: n = 0
    For v = 1 To 0 Step 0: n = n + 1: If n > 9 Then Exit For
    Next: P v: P n: n = 0
    For v = 1 To 1 Step 0: n = n + 1: If n > 9 Then Exit For
    Next: P v: P n: n = 0
    For v = 1 To 3 Step "1": n = n + 1: Next: P v: P n: n = 0
    For v = 3 To 1 Step -1: n = n + 1: Next: P v: P n: n = 0
    For v = 1 To 5 Step 2: n = n + 1: Next: P v: P n: n = 0
    For v = 2147483646 To 2147483647: n = n + 1: Next: P v: P n: n = 0
    For_Variants = Done()
End Function
Public Function For_Declared() As String
    Dim y As Byte, i As Integer, l As Long, s As Single, d As Double, c As Currency, t1 As Date, q As LongLong, n As Long
    On Error Resume Next
    For y = 250 To 255: n = n + 1: Next: P y: P n: n = 0
    For y = 250 To 254: n = n + 1: Next: P y: P n: n = 0
    For y = 3 To 1 Step -1: n = n + 1: Next: P y: P n: n = 0
    For y = 2 To 0 Step -1: n = n + 1: Next: P y: P n: n = 0
    For i = 32765 To 32767: n = n + 1: Next: P i: P n: n = 0
    For i = 1 To 2.5: n = n + 1: Next: P i: P n: n = 0
    For i = 1 To 3.5: n = n + 1: Next: P i: P n: n = 0
    For i = 1 To 40000: n = n + 1: If n > 9 Then Exit For
    Next: P i: P n: n = 0
    For i = 1 To 3 Step 0.4: n = n + 1: If n > 9 Then Exit For
    Next: P i: P n: n = 0
    For i = 1 To 3 Step 0.6: n = n + 1: If n > 9 Then Exit For
    Next: P i: P n: n = 0
    For d = 0 To 1 Step 0.1: n = n + 1: Next: P d: P n: n = 0
    For s = 0 To 1 Step 0.1: n = n + 1: Next: P s: P n: n = 0
    For c = 0 To 1 Step 0.1: n = n + 1: Next: P c: P n: n = 0
    For t1 = #1/1/2000# To #1/3/2000#: n = n + 1: Next: P t1: P n: n = 0
    For l = 1 To 10: l = l + 1: n = n + 1: Next: P l: P n: n = 0
    For l = 2147483646 To 2147483647: n = n + 1: Next: P l: P n: n = 0
    For q = 1 To 3: n = n + 1: Next: P q: P n: n = 0
    For i = "1" To "3": n = n + 1: Next: P i: P n: n = 0
    l = 1: For l = 5 To l + 3: n = n + 1: Next: P l: P n: n = 0
    l = 3: For i = 1 To l: l = 5: n = n + 1: Next: P i: P n: n = 0
    For i = T("from", 1) To T("to", 2) Step T("step", 1): trail = trail & i & " ": Next: P trail: trail = ""
    For i = 1 To 3: If i = 2 Then Exit For
    Next: P i
    For i = 1 To 2: For l = 1 To 2: trail = trail & i & l & " ": Next l, i: P trail: trail = ""
    For i = 5 To 1: n = n + 1: Next: P i: P n: n = 0
    For_Declared = Done()
End Function
Public Function For_Errors() As String
    Dim i As Long, n As Long, v As Variant
    On Error Resume Next
    For i = 1 To Bad("to")
        trail = trail & "body" & i & " "
    Next
    trail = trail & "after" & i & " ": P Went()
    For i = Bad("from") To 3
        trail = trail & "body" & i & " "
    Next
    trail = trail & "after" & i & " ": P Went()
    For i = 1 To 2 Step Bad("step")
        trail = trail & "body" & i & " "
    Next
    trail = trail & "after" & i & " ": P Went()
    For Each v In BadV("each")
        trail = trail & "body "
    Next
    trail = trail & "after ": P Went()
    For Each v In CVar(5)
        trail = trail & "body "
    Next
    trail = trail & "after ": P Went()
    For i = 1 To 3
        If i = 2 Then n = Bad("in")
        trail = trail & "body" & i & " "
    Next
    trail = trail & "after ": P Went()
    GoTo Inside
    For i = 1 To 3
Inside:
        trail = trail & "in" & i & " "
    Next
    trail = trail & "after" & i & " ": P Went()
    For i = 1 To 3
        If i = 2 Then GoTo Out
    Next
Out:
    trail = trail & "out" & i & " ": P Went()
    For_Errors = Done()
End Function
Public Function Each_Things() As String
    Dim v As Variant, w As Variant, a() As Long, b(1 To 3) As String, c As New Collection, n As Long, o As Object, e As Variant, m(1, 2) As Long
    On Error Resume Next
    For Each v In Array(1, "x", Null): P v: Next: P v
    For Each v In Array(): n = n + 1: Next: P v: P n
    b(1) = "a": b(2) = "b": b(3) = "c"
    For Each v In b: P v: v = "z": Next: P b(2): P v
    For Each v In a: n = n + 1: Next: P v: P n: n = 0
    c.Add 5: c.Add "six", "k": c.Add 7
    For Each v In c: P v: Next: P v
    For Each v In o: n = n + 1: Next: P v: P n: n = 0
    For Each v In e: n = n + 1: Next: P v: P n: n = 0
    w = Array(1, 2, 3)
    For Each v In w: w = 5: P v: Next: P w
    For Each v In CVar("abc"): n = n + 1: Next: P n: n = 0
    m(0, 0) = 1: m(1, 0) = 2: m(0, 1) = 3: m(1, 1) = 4: m(0, 2) = 5: m(1, 2) = 6
    For Each v In m: trail = trail & v & " ": Next: P trail: trail = ""
    For Each v In c: c.Remove 1: trail = trail & v & " ": Next: P trail: P c.Count: trail = ""
    c.Add 1: c.Add 2: c.Add 3
    For Each v In c: If c.Count < 8 Then c.Add v * 10
        trail = trail & v & " ": Next: P trail: P c.Count: trail = ""
    For Each v In w: n = n + 1: Next: P n: P v
    Each_Things = Done()
End Function
Public Function Do_Loops() As String
    Dim n As Long, s As String
    On Error Resume Next
    Do: n = n + 1: Loop Until n >= 3: P n
    Do While n > 0: n = n - 1: Loop: P n
    Do Until n = 2: n = n + 1: Loop: P n
    Do: n = n + 1: If n = 7 Then Exit Do
    Loop: P n
    Do: n = n + 1: Loop While n < 3: P n
    While n > 0: n = n - 2: Wend: P n
    Do While Null: n = 99: Loop: P n
    Do Until Null: n = n + 1: If n > 5 Then Exit Do
    Loop: P n
    Do While "1": n = 50: Exit Do: Loop: P n
    Do While "abc": n = 60: Exit Do: Loop: P n
    Do While Bad("while"): trail = trail & "body ": Loop: trail = trail & "after ": P Went()
    n = 0
    Do: trail = trail & "body ": n = n + 1: If n > 3 Then Exit Do
    Loop Until Bad("until"): trail = trail & "after ": P Went()
    While Bad("while"): trail = trail & "body ": Wend: trail = trail & "after ": P Went()
    Do_Loops = Done()
End Function

' ---- Where a program goes on after an error
Public Function Flow_If() As String
    Dim n As Long
    On Error Resume Next
    If Bad("if") Then
        trail = trail & "then "
    Else
        trail = trail & "else "
    End If
    trail = trail & "after ": P Went()
    If Bad("if") Then trail = trail & "then " Else trail = trail & "else "
    trail = trail & "after ": P Went()
    If Bad("if") Then trail = trail & "then1 ": trail = trail & "then2 "
    trail = trail & "after ": P Went()
    If False Then
        trail = trail & "then "
    ElseIf Bad("elseif") Then
        trail = trail & "elseif "
    Else
        trail = trail & "else "
    End If
    trail = trail & "after ": P Went()
    Select Case Bad("select")
        Case 0: trail = trail & "case0 "
        Case 1: trail = trail & "case1 "
        Case Else: trail = trail & "caseelse "
    End Select
    trail = trail & "after ": P Went()
    Select Case 5
        Case 1: trail = trail & "case1 "
        Case Bad("case"): trail = trail & "casebad "
        Case 5: trail = trail & "case5 "
        Case Else: trail = trail & "caseelse "
    End Select
    trail = trail & "after ": P Went()
    n = 7
    n = Bad("assign") + 1: trail = trail & n & " after ": P Went()
    trail = trail & T("a") & Bad("b") & T("c"): trail = trail & "after ": P Went()
    With Nothing_()
        trail = trail & "in "
        n = .Count
        trail = trail & "in2 "
    End With
    trail = trail & "after ": P Went()
    If T("a", False) And Bad("b") Then trail = trail & "then "
    trail = trail & "after ": P Went()
    If T("a", True) Or T("b", True) Then trail = trail & "then "
    P Went()
    Call Raises2
    trail = trail & "after ": P Went()
    Flow_If = Done()
End Function
Private Function Nothing_() As Collection
End Function
Private Sub Raises2()
    trail = trail & "r1 "
    Bad "r"
    trail = trail & "r2 "
End Sub
Private Function Handled(ByVal how As Long) As String
    Dim n As Long, zero As Long
    On Error GoTo Trouble
    Select Case how
        Case 1: trail = trail & "a ": n = 1 / zero: trail = trail & "b "
        Case 2: trail = trail & "a ": n = 1 / zero: trail = trail & "b "
        Case 3: trail = trail & "a ": Raises2: trail = trail & "b "
        Case 4
            On Error GoTo 0
            On Error GoTo Trouble
            Err.Raise 5
            trail = trail & "b "
        Case 5
            n = 1 / zero
        Case 6
10          trail = trail & Erl & " "
20          n = 1 / zero
30          trail = trail & Erl & " "
        Case 7
            Err.Raise 7
        Case 8
            On Error Resume Next
            n = 1 / zero
            trail = trail & Err.Number & " "
            On Error GoTo Trouble
            trail = trail & Err.Number & " "
            On Error GoTo 0
            trail = trail & Err.Number & " "
            On Error Resume Next
            n = 1 / zero
            On Error GoTo 0
            trail = trail & Err.Number & " "
            On Error Resume Next
            n = 1 / zero
            On Error Resume Next
            trail = trail & Err.Number & " "
            n = 1 / zero
            Quiet
            trail = trail & Err.Number & " "
            Quiet2
            trail = trail & Err.Number & " "
            Exit Function
        Case 9
            n = 1 / zero
            trail = trail & "behind "
    End Select
Done1:
    trail = trail & "done " & Err.Number & " "
    Exit Function
Trouble:
    trail = trail & "trouble " & Err.Number & " " & Erl & " "
    Select Case how
        Case 1: Resume Next
        Case 2: zero = 1: Resume
        Case 3: Resume Next
        Case 4: Resume Done1
        Case 5
            On Error GoTo Other
            trail = trail & Err.Number & " "
            n = 1 / zero
        Case 6: Resume Next
        Case 7
            trail = trail & "falls "
        Case 9
            On Error GoTo -1
            trail = trail & Err.Number & " "
            On Error GoTo Other
            zero = 0
            n = 5 \ zero
            trail = trail & "never "
    End Select
    trail = trail & "end " & Err.Number & " "
    Exit Function
Other:
    trail = trail & "other " & Err.Number & " "
    Resume Next
End Function
Private Sub Quiet()
End Sub
Private Sub Quiet2()
    On Error Resume Next
End Sub
Public Function Flow_Handlers() As String
    Dim i As Long
    On Error Resume Next
    For i = 1 To 9
        trail = trail & Handled(i): P Went()
    Next
    Flow_Handlers = Done()
End Function
Private Sub Numbered1()
100 trail = trail & Erl & " "
110 Err.Raise 5
End Sub
Private Sub Numbered2()
    On Error Resume Next
200 Err.Raise 5
    trail = trail & Erl & " "
Name1: Err.Raise 5
    trail = trail & Erl & " "
    Dim n As Long
210 n = 5: Err.Raise 5
    trail = trail & Erl & " "
    Numbered1
    trail = trail & Erl & " "
    Err.Clear
    trail = trail & Erl & " "
220
    Err.Raise 5
    trail = trail & Erl & " "
99999 Err.Raise 5
    trail = trail & Erl & " "
End Sub
Public Function Flow_Erl() As String
    On Error Resume Next
    trail = trail & Erl & " "
    Numbered2
    trail = trail & Erl & " ": P Went()
300 Numbered1
    trail = trail & Erl & " ": P Went()
    Flow_Erl = Done()
End Function
Private Sub Resume1()
    Resume Next
End Sub
Private Sub Return1()
    Return
End Sub
Public Function Flow_Alone() As String
    Dim n As Long
    On Error Resume Next
    Resume1: P Went()
    Return1: P Went()
    GoSub A: trail = trail & "back ": P Went()
    n = 2: On n GoSub A, B: trail = trail & "back ": P Went()
    n = 0: On n GoSub A, B: trail = trail & "back ": P Went()
    n = 3: On n GoSub A, B: trail = trail & "back ": P Went()
    n = -1: On n GoSub A, B: trail = trail & "back ": P Went()
    n = 256: On n GoSub A, B: trail = trail & "back ": P Went()
    On 1.5 GoSub A, B: trail = trail & "back ": P Went()
    On 2.5 GoSub A, B: trail = trail & "back ": P Went()
    On "2" GoSub A, B: trail = trail & "back ": P Went()
    GoSub C: trail = trail & "back ": P Went()
    n = 1: On n GoTo D, E
    trail = trail & "none "
D:  trail = trail & "D "
E:  trail = trail & "E ": P Went()
    Flow_Alone = Done()
    Exit Function
A:  trail = trail & "A ": Return
B:  trail = trail & "B ": Return
C:  trail = trail & "C ": GoSub A: trail = trail & "C2 ": Return
End Function
Private Sub Raised(ByVal how As Long)
    Select Case how
        Case 1: Err.Raise 5
        Case 2: Err.Raise 1000
        Case 3: Err.Raise 5, "me", "mine"
        Case 4: Err.Raise vbObjectError + 1, "me", "mine", "help.chm", 77
        Case 5: Err.Raise 0
        Case 6: Err.Raise -1
        Case 7: Err.Raise 70000
        Case 8: Err.Raise 65535
        Case 9: Err.Raise 5, , "only text"
        Case 10: Err.Raise 5, "", ""
        Case 11: Error 11
        Case 12: Error 0
        Case 13: Error 1000
        Case 14: Error 65536
        Case 15: Err.Raise "11"
        Case 16: Err.Raise 11.5
        Case 17: Err.Number = 11: Err.Description = "mine": Err.Source = "me": Err.Raise 13
        Case 18: Err.Number = 11: Err.Raise Err.Number
        Case 19: Err.Raise 13, , "first"
        Case 20: Err.Raise 440
        Case 21: Err.Raise 512
        Case 22: Err.Raise -2147467259
        Case 23: Err.Raise -2146828275
        Case 24: Err.Raise -2146828235
        Case 25: Err.Raise 1004
    End Select
End Sub
Public Function Raise_All() As String
    Dim i As Long, s As String
    On Error Resume Next
    For i = 1 To 25
        Err.Clear
        Raised i
        s = s & i & ": | " & Err.Number & " | " & Err.Source & " | " & IIf(Err.Description = Error$(5), "text of 5", IIf(Err.Description = Error$(1000), "text of 1000", IIf(Err.Description = Error$(11), "text of 11", IIf(Err.Description = Error$(13), "text of 13", IIf(Err.Description Like "Auto*", "Auto", Err.Description))))) & " | " & Err.HelpContext & " | " & Len(Err.HelpFile) & vbLf
    Next
    Err.Clear
    s = s & Err.Number & "," & Err.Source & "," & Err.Description & "," & Err.HelpContext & "," & Err.HelpFile & vbLf
    Err.Number = 11
    s = s & Err.Number & "," & Err.Source & "," & Len(Err.Description) & "," & Err.HelpContext & vbLf
    Err.Clear: Err.Description = "mine"
    s = s & Err.Number & "," & Err.Source & "," & Err.Description & "," & Err.HelpContext & vbLf
    Err.Clear: Error 11
    s = s & Err & "," & Err.Source & "," & (Err.Description = Error$(11)) & "," & (Err.Description = Error$) & "," & Err.HelpContext & vbLf
    Raise_All = s
End Function

' ---- What is worked out first
Private Function Bump(x As Long) As Long
    x = x + 10
    Bump = x
End Function
Private Function BumpV(x As Variant) As Variant
    x = x + 10
    BumpV = x
End Function
Private Function BumpText(x As String) As String
    x = x & "!"
    BumpText = x
End Function
Private Function Two(ByVal a As Variant, ByVal b As Variant, Optional ByVal c As Variant) As String
    Two = a & "," & b
End Function
Private Function TwoRef(a As Variant, b As Variant) As String
    TwoRef = a & "," & b
End Function
Private Function TwoLong(a As Long, b As Long) As String
    TwoLong = a & "," & b
End Function
Private Function TwoLongVal(ByVal a As Long, ByVal b As Long) As String
    TwoLongVal = a & "," & b
End Function
Public Function Order_Operands() As String
    Dim x As Long, v As Variant, s As String, a(40) As Long, i As Long, d As Double, w As Variant
    On Error Resume Next
    x = 1: P x + Bump(x)
    x = 1: P Bump(x) + x
    x = 1: P x + Bump(x) + x
    x = 1: P x * 2 + Bump(x)
    x = 1: P x & Bump(x) & x
    x = 1: P x = Bump(x)
    x = 1: P x < Bump(x)
    v = 1: P v + BumpV(v)
    v = 1: P BumpV(v) + v
    v = 1: P v & BumpV(v) & v
    v = 1: P v = BumpV(v)
    v = 1: P (v) + BumpV(v)
    s = "a": P s & BumpText(s) & s
    s = "a": P s = BumpText(s)
    d = 1: x = 1: P d + Bump(x) + d
    x = 1: P Two(x, Bump(x))
    x = 1: P Two(Bump(x), x)
    v = 1: P Two(v, BumpV(v))
    v = 1: P TwoRef(v, BumpV(v))
    x = 1: P TwoRef(x, Bump(x))
    x = 1: P TwoLong(x, Bump(x))
    x = 1: P TwoLongVal(x, Bump(x))
    a(1) = 5: a(11) = 6: i = 1: P a(i) + Bump(i)
    i = 1: P Bump(i) + a(i)
    i = 1: a(i) = Bump(i): P a(1): P a(11)
    i = 1: a(Bump(i)) = i: P a(11)
    a(T("index", 3)) = T("value", 9): P Went()
    P Two(T("1"), T("2"), T("3")): P Went()
    P Two(c:=T("c"), b:=T("b"), a:=T("a")): P Went()
    P T("a") + T("b") * T("c"): P Went()
    P (T("a") + T("b")) * T("c") ^ T("d"): P Went()
    P T("a", False) And T("b"): P Went()
    P IIf(T("a", True), T("b"), T("c")): P Went()
    x = 1: x = x + Bump(x): P x
    v = Array(1, 2, 3): i = 0: v(i) = Bump(i): P v(0)
    v = Array(1, 2, 3): w = v: w(0) = 9: P v(0)
    Order_Operands = Done()
End Function

' ---- Calls
Private Sub ChangeV(v As Variant)
    v = "changed"
End Sub
Private Sub ChangeV2(v As Variant)
    trail = trail & TypeName(v) & " " & VarType(v) & " "
    v = 70000
End Sub
Private Sub ChangeL(l As Long)
    l = 77
End Sub
Private Sub ChangeZ(z As String)
    z = z & "+"
End Sub
Private Sub ChangeA(a() As Long)
    ReDim a(1 To 2): a(1) = 8
End Sub
Private Sub ChangeR(r As Inner)
    r.a = 5: r.b = "five"
End Sub
Private Sub Given(ParamArray p() As Variant)
    Dim i As Long
    trail = trail & LBound(p) & ".." & UBound(p) & " "
    For i = 0 To UBound(p)
        trail = trail & TypeName(p(i)) & " "
        If Not IsError(p(i)) Then p(i) = p(i) & "*"
    Next
End Sub
Private Function Opt(a As Long, Optional b As Variant, Optional c As Long, Optional d As Long = 7, Optional e As String = "e", Optional f1 As Variant = 3) As String
    Opt = a & "," & IsMissing(b) & "," & TypeName(b) & "," & c & "," & IsMissing(c) & "," & d & "," & e & "," & f1 & "," & IsMissing(f1)
End Function
Private Function Conv(ByVal l As Long, ByVal s As String, ByVal b As Boolean, ByVal d As Date) As String
    Conv = l & "," & s & "," & b & "," & CDbl(d)
End Function
Private Function PassMissing(Optional v As Variant) As String
    PassMissing = IsMissing(v) & "," & Opt(1, v)
End Function
Public Function Call_All() As String
    Dim v As Variant, l As Long, i As Integer, z As String, a() As Long, r As Inner, f4 As String * 4, x(2) As Variant, o As Outer
    On Error Resume Next
    l = 5: ChangeV l: P l
    z = "z": ChangeV z: P z
    i = 5: ChangeV2 i: P i: P Went()
    v = 5: ChangeV2 v: P v: P Went()
    x(1) = 5: ChangeV2 x(1): P x(1): P Went()
    many(1) = 5: ChangeV2 many(1): P many(1): P Went()
    l = 5: ChangeV2 (l): P l: P Went()
    l = 5: ChangeV2 l + 0: P l: P Went()
    v = 5&: ChangeL (v): P v
    l = 1: ChangeL l: P l
    x(0) = 1&: many(0) = 1: ChangeL many(0): P many(0)
    o.i.a = 1: ChangeL o.i.a: P o.i.a
    o.v = 1: ChangeV2 o.v: P o.v: P Went()
    f4 = "ab": ChangeZ f4: P f4
    o.f = "ab": ChangeZ o.f: P o.f
    z = "ab": ChangeZ z: P z
    v = "ab": ChangeZ (v): P v
    ChangeA a: P UBound(a): P a(1)
    ChangeR r: P r.a: P r.b
    ChangeR o.i: P o.i.a: P o.i.b
    Given: P Went()
    l = 1: z = "z": v = 2.5: Given l, z, v, , 5: P l: P z: P v: P Went()
    Given x: P Went()
    Given a: P Went()
    P Opt(1): P Opt(1, 2, 3, 4, "x", 9): P Opt(1, , , 5): P Opt(1, e:="y"): P Opt(e:="y", a:=3)
    P Opt(1, Null): P Opt(1, , "5"): P Opt(1, , "x"): P PassMissing(): P PassMissing(5)
    P Conv("5", 1.5, "True", "02.01.2000"): P Conv(2.5, True, 0, 1.5): P Conv("x", "", 0, 0): P Conv(Null, "", 0, 0): P Conv(1, Null, 0, 0): P Conv(1, Empty, Empty, Empty): P Conv(3000000000#, "", 0, 0)
    Call_All = Done()
End Function
Private Function Again(ByVal n As Long) As Variant
    If n <= 1 Then Again = CDec(1) Else Again = Again(n - 1) * n
End Function
Private Function Counted(Optional ByVal first As Boolean) As Long
    Static n As Long, s As String
    If first Then n = 0
    n = n + 1
    Counted = n
End Function
Private Static Function Counted2() As Long
    Dim n As Long
    n = n + 2
    Counted2 = n
End Function
Private Property Get Prop(ByVal i As Long) As Long
    Prop = many(i)
End Property
Private Property Let Prop(ByVal i As Long, ByVal v As Long)
    trail = trail & "let" & i & "=" & v & " "
    many(i) = v
End Property
Public Function Call_More() As String
    On Error Resume Next
    P Again(20): P Again(27): P Again(28)
    P Counted(True): P Counted(): P Counted(): Counted2: Counted2: P Counted2() Mod 6
    Prop(1) = 5: P Prop(1): Prop(1) = "7": P Prop(1): Prop(1) = "x": P Prop(1): Prop(2) = Prop(1) + 1: P Prop(2): P Went()
    Prop(9) = 1: P Went()
    Call_More = Done()
End Function
Private Sub Deep0()
    counter = counter + 1
    Deep0
End Sub
Private Sub Deep1(ByVal a As Variant, ByVal b As Variant, ByVal c As Variant)
    Dim d As Variant, e As Variant, f1 As Variant, g As Variant
    counter = counter + 1
    Deep1 a, b, c
End Sub
Private Function Deep2(ByVal n As Long) As Long
    counter = counter + 1
    Deep2 = Deep2(n + 1) + 1
End Function
Public Function Deep_All() As String
    On Error Resume Next
    counter = 0: Deep0: P Err.Number: Err.Clear: P counter
    counter = 0: Deep1 1, 2, 3: P Err.Number: Err.Clear: P counter
    counter = 0: P Deep2(1): P counter
    Deep_All = Done()
End Function

' ---- Arrays
Public Function Array_All() As String
    Dim a() As Long, v As Variant, b(3) As Long, c(1 To 3, -1 To 1) As Integer, s() As String, x() As Variant, i As Long, w As Variant, r() As Inner, f3(2) As String * 3
    On Error Resume Next
    P UBound(a): P LBound(a): ReDim a(-1): P UBound(a): ReDim a(5 To 3): P UBound(a): ReDim a(5 To 4): P UBound(a): P LBound(a)
    ReDim a(0): P UBound(a): ReDim a(-3 To -1): P LBound(a): P UBound(a): a(-2) = 5: P a(-2): P a(0)
    ReDim Preserve a(-3 To 1): P a(-2): P UBound(a): ReDim Preserve a(1 To 2): P a(1): P LBound(a): P UBound(a)
    ReDim a(2, 2): a(1, 1) = 4: P UBound(a, 2): P UBound(a, 3): P a(1): ReDim Preserve a(2, 4): P a(1, 1): P UBound(a, 2): ReDim Preserve a(3, 4): P UBound(a): P a(1, 1): ReDim Preserve a(5): P UBound(a)
    Erase a: P UBound(a): Erase a: b(1) = 5: Erase b: P b(1): P UBound(b): P LBound(c, 2): P UBound(c, 1): c(4, 0) = 1: c(1, 2) = 1
    P b(4): P b(-1): P b(1.5): P b(2.5): P b("2"): P b("x"): P b(Null): P b(True)
    v = b: v(1) = 9: P b(1): P v(1): P TypeName(v): P VarType(v): ReDim v(2): P TypeName(v): P UBound(v): P v(0): ReDim v(1) As Long: P TypeName(v): ReDim Preserve v(4): P TypeName(v): P UBound(v)
    v = 5: P UBound(v): P v(0): v = Empty: ReDim v(2): P TypeName(v): v(0) = "x": ReDim Preserve v(3): P v(0): Erase v: P TypeName(v): P UBound(v)
    v = Array(): P UBound(v): P LBound(v): ReDim Preserve v(1): P UBound(v): v = Split("", ","): P UBound(v): P LBound(v)
    a = b: P UBound(a): a(0) = 1: P b(0): s = Split("a b c"): P UBound(s): P s(2): x = Array(1, 2): P UBound(x): x(0) = b: P x(0)(0): x(0)(1) = 7: P x(0)(1)
    a = Array(1, 2): s = Array("a"): x = b: a = v
    ReDim r(1): r(1).a = 5: r(1).b = "q": w = 5: P r(1).a: ReDim Preserve r(2): P r(1).b: P r(2).b
    f3(1) = "abcdef": P f3(1): P f3(0): ReDim a(1 To 1, 1 To 2, 1 To 3): P UBound(a, 3): P UBound(a, 0): P UBound(a, 4)
    v = Array(1, Array(2, 3), "x"): P v(1)(1): v(1)(1) = 9: P v(1)(1): P IsArray(v(1)): P v(1, 1): ReDim a(2): For Each w In a: ReDim a(5): P UBound(a): Next: P UBound(a)
    ReDim a(40000): P UBound(a): ReDim a(2000000000): P UBound(a): ReDim a(3000000000#): P UBound(a)
    Array_All = Done()
End Function

' ---- Types, enumerations, fixed texts, LSet, RSet, Mid
Public Function Type_All() As String
    Dim o As Outer, q As Outer, s As String, f3 As String * 3, b As Bytes4, l As Long1, m As Mixed, c As Color, v As Variant, z As String
    On Error Resume Next
    P o.n: P o.i.b: P Len(o.f): P Asc(o.f): P o.v: P UBound(o.l): P UBound(o.d): o.f = "abcdef": P o.f: o.f = "x": P o.f: P o.f = "x": P o.f = "x   "
    o.i.a = 5: o.i.b = "t": o.l(2) = 7: ReDim o.d(2): o.d(1) = 1.5: o.v = Array(1, 2): q = o: q.i.a = 6: q.l(2) = 8: q.d(1) = 2.5: q.v(0) = 9: P o.i.a: P o.l(2): P o.d(1): P o.v(0): P q.i.b: P q.v(0)
    P f3: P Len(f3): f3 = "ab": P f3 & "|": f3 = "abcdef": P f3: f3 = 5: P f3 & "|": P f3 = "5": P f3 = 5: f3 = "": P f3 = "   ": f3 = vbNullString: P f3 & "|"
    s = "abc": LSet s = "x": P s & "|": RSet s = "y": P s & "|": LSet s = "abcdef": P s: RSet s = "uvwxyz": P s: s = "": LSet s = "abc": P s
    f3 = "abc": RSet f3 = "z": P f3
    l.l = &H1020304: LSet b = l: P b.b(0): P b.b(3): b.b(0) = 255: LSet l = b: P l.l
    P Len(o): P Len(b): P LenB(b): P Len(m): P LenB(m): P LenB(o): P Len(l): P Len(f3): P LenB(f3)
    P Red: P Green: P Blue: P Low: P Mask: P Color.Blue: c = 5: P c: P TypeName(c): c = Blue + 100: P c: P Red Or Green
    z = "abcdef": Mid(z, 2, 2) = "XYZ": P z: Mid(z, 5) = "12345": P z: Mid(z, 3, 0) = "q": P z: Mid(z, 0, 1) = "q": P z: Mid(z, 7, 1) = "q": P z: Mid(z, 6, 5) = "q": P z: Mid$(z, 1) = "": P z: Mid(z, 2, -1) = "q": P z
    v = "abc": Mid(v, 2, 1) = "Z": P v: v = 12345: Mid(v, 2, 1) = "9": P v: P TypeName(v): z = "abc": MidB(z, 1, 2) = "Q": P z: Mid(f3, 1, 1) = "K": P f3
    Mid(z, 1, 1) = 5: P z: Mid(z, 1, 1) = Null: P z
    Type_All = Done()
End Function
Public Function Const_All() As String
    On Error Resume Next
    P Text1: P Sum1: P Quot1: P Neg1: P Big1: P Cur1: P Byte1: P Dat1: P Log1: P Pow1: P Mod1: P Int1: P Str1: P Len1
    Const local1 = Sum1 * 2, local2 As Double = 1, local3 = "x" = "X", local4 = Not 5, local5 = 5 And 3, local6 = "b" > "a", local7 = 10 / 4, local8 = 10 \ 4, local9 = 1.5!, local10 = 2 ^ 0.5, local11 = &HFF, local12 = &HFFFF, local13 = -&H8000, local14 = "a" Like "a", local15 = 1 = 1
    P local1: P local2: P local3: P local4: P local5: P local6: P local7: P local8: P local9: P local10: P local11: P local12: P local13: P local14: P local15
    Const_All = Done()
End Function
Public Function Literal_All() As String
    On Error Resume Next
    P 32767: P 32768: P -32768: P 2147483647: P 2147483648#: P &H7FFF: P &H8000: P &HFFFF: P &H10000: P &HFFFFFFFF: P &H8000&: P &HFFFF&: P &O17: P &O177777: P &17: P 1E3: P 1.: P .5: P 1.5: P 1E-3: P 1D3: P 5%: P 5&: P 5^: P 5!: P 5#: P 5@: P 1E+300: P 12345678901234567890#: P 0.1: P 1E-320: P &H7FFFFFFFFFFFFFFF^: P &HFFFFFFFFFFFFFFFF^: P &H8000000000000000^
    P #1/2/45#: P #1/2/29#: P #1/2/30#: P #1/2/49#: P #1/2/50#: P #1/2/99#: P #1/2/00#: P #1/2/100#: P #1/2/9999#: P #1:30:00 PM#: P #5:00:00 PM#: P #1/2/2003 4:05:06 AM#: P #12/31/1899#: P #12/30/1899#: P #12/29/1899 6:00:00 AM#
    P 200 * 200: P 200& * 200: P 32767 + 1: P 1 / 3: P 10 / 5: P 7 \ 2: P 2 ^ 3: P 5 Mod 3: P 1 = 1: P "a" & 1: P "1" + 1: P 1 + "1": P True + True: P Not 0: P Not True: P -True: P 1 & 2
    Literal_All = Done()
End Function
Public Function Conditional_All() As String
    #Const Mine = 5
    #Const Name1 = "x"
    #If VBA7 Then
        P "VBA7"
    #End If
    #If VBA6 Then
        P "VBA6"
    #End If
    #If Win64 Then
        P "Win64"
    #ElseIf Win32 Then
        P "only Win32"
    #End If
    #If Win32 Then
        P "Win32"
    #End If
    #If Win16 Then
        P "Win16"
    #End If
    #If Mac Then
        P "Mac"
    #End If
    #If MAC_OFFICE_VERSION Then
        P "MacOffice"
    #End If
    #If Unknown1 Then
        P "Unknown"
    #Else
        P "not Unknown"
    #End If
    #If Mine = 5 And Not Unknown1 Then
        P "Mine"
    #End If
    #If Name1 = "x" Then
        P "Name1"
    #End If
    #If Mine > 4 Or Win16 Then
        P "more"
    #End If
    #If VBA7 = 1 Then
        P "VBA7=1"
    #ElseIf VBA7 = -1 Then
        P "VBA7=-1"
    #End If
    #If Mine Then
        #If False Then
            P "inner false"
        #Else
            P "inner else"
        #End If
    #End If
    P Len(LongPtr1())
    Conditional_All = Done()
End Function
Private Function LongPtr1() As Variant
    Dim p1 As LongPtr
    LongPtr1 = p1
    P TypeName(p1)
End Function
Public Function Select_All() As String
    Dim v As Variant, s As String, i As Long, y As Byte
    On Error Resume Next
    For Each v In Array(1, 3, 5.5, 7, "5", "abc", Null, Empty, True, #1/2/2000#, "10", -1, 1E+300)
        Select Case v
            Case 1, 2: P "1,2"
            Case 3 To 6: P "3 To 6"
            Case Is > 100: P ">100"
            Case "abc": P "abc"
            Case Else: P "else"
        End Select
        P Empty
    Next
    For Each v In Array("a", "B", "bb", "", "z", 5)
        s = "none": s = v
        Select Case s
            Case "a" To "c": P "a To c"
            Case "A", "B": P "A,B"
            Case "": P "empty"
            Case Is >= "y": P ">=y"
            Case 5: P "5"
            Case Else: P "else"
        End Select
    Next
    Select Case T("what", 5)
        Case T("1", 1), T("2", 5), T("3", 5): trail = trail & "in "
        Case T("4", 5): trail = trail & "never "
    End Select
    P Went()
    Select Case True
        Case 1 > 2: P "no"
        Case 2 > 1: P "yes"
    End Select
    Select Case 5
    End Select
    y = 5
    Select Case y
        Case 300: P "300"
        Case -1 To 5: P "-1 To 5"
    End Select
    Select_All = Done()
End Function
Public Function With_All() As String
    Dim c As Collection, d As Collection, o As Outer, a(2) As Inner, i As Long, v As Variant
    On Error Resume Next
    Set c = New Collection: Set d = c
    With c
        .Add 1
        Set c = New Collection
        .Add 2
        P .Count
        With d
            .Add 3: P .Count
        End With
        P .Item(1)
    End With
    P c.Count: P d.Count
    With o
        .n = 5: .i.a = 6
        With .i
            .b = "in": P .a
        End With
        P .i.b
    End With
    P o.n
    i = 1
    With a(i)
        i = 2: .a = 9
    End With
    P a(1).a: P a(2).a
    With d
        P !x
        P .Item(5)
    End With
    With New Collection
        .Add "n": P .Count
    End With
    With_All = Done()
End Function
Public Function Object_Operators() As String
    Dim o As Object, c As Object, v As Variant, r As Variant, n As New Collection
    On Error Resume Next
    r = Empty: r = o + 1: P r
    r = Empty: r = o & "x": P r
    r = Empty: r = o = 1: P r
    r = Empty: r = Not o: P r
    r = Empty: r = -o: P r
    r = Empty: r = o And 1: P r
    r = Empty: r = c.Count: P r
    r = Empty: r = o Is Nothing: P r
    r = Empty: r = TypeOf o Is Collection: P r
    r = Empty: r = TypeOf n Is Collection: P r
    r = Empty: r = TypeOf n Is Object: P r
    r = Empty: r = n Is Nothing: P r
    Set n = Nothing: r = Empty: r = n Is Nothing: P r
    Set c = New Collection
    r = Empty: r = c + 1: P r
    r = Empty: r = c & "x": P r
    r = Empty: r = c: P r
    r = Empty: r = c = c: P r
    r = Empty: r = c = 1: P r
    r = Empty: r = Len(c): P r
    r = Empty: r = CStr(c): P r
    r = Empty: r = IsNumeric(c): P r
    r = Empty: r = TypeName(c): P r
    r = Empty: r = VarType(c): P r
    r = Empty: r = IsObject(c): P r
    r = Empty: r = IsObject(o): P r
    r = Empty: r = VarType(o): P r
    r = Empty: r = TypeName(o): P r
    r = Empty: r = IsEmpty(o): P r
    Set v = c: r = Empty: r = v + 1: P r
    Set v = Nothing: r = Empty: r = v + 1: P r
    r = Empty: r = v = 1: P r
    r = Empty: r = v & "x": P r
    r = Empty: r = v Is Nothing: P r
    Set r = c: P r Is c
    v = Empty: r = Empty: r = v Is Nothing: P r
    Set c = v: P 0
    c = 5: P 0
    v.Add 5: P 0
    If o Then P 1 Else P 2
    P 0
    If c Then P 1 Else P 2
    P 0
    Object_Operators = Done()
End Function
Public Function Limits_All() As String
    Dim i As Long, s As String
    On Error Resume Next
    P Sin(1E+15): P Sin(9.2E+18): P Sin(9.3E+18): P Cos(1E+19): P Tan(1E+19): P Sin(-1E+19)
    P CDate("67536,5"): P CDate("65535,5"): P CDate("65537,5"): P CDate("100000,5")
    P CDbl("1e4999"): P CDbl("1e5000"): P CDbl("1e9999"): P CDbl("1e10000"): P CDbl("1e32767"): P CDbl("1e32768"): P CDbl("1e65536"): P CDbl("1e99999"): P CDbl("1e100000"): P CDbl("1e999999"): P CDbl("1e-9999"): P CDbl("1e-10000"): P CDbl("1e-32769"): P CDbl("1e-99999"): P CDbl("1e-100000"): P CDbl("1e000001")
    P CDbl("+5" & ChrW(8364)): P CDbl("(5" & ChrW(8364) & ")"): P CDbl("(" & ChrW(8364) & "5)"): P CDbl(ChrW(8364) & "(5)"): P CDbl("1e5-"): P CDbl("5-" & ChrW(8364)): P CDbl("5+"): P CDbl("(5"): P CDbl("5" & ChrW(8364) & ChrW(8364)): P CDbl(ChrW(8364)): P CDbl("5 " & ChrW(8364) & " "): P CDbl("1.000 " & ChrW(8364))
    s = "a" _
        & "b" _
        & "c"
    P s
    For i = 1 To 3: s = s & i: Next i: P s
    If True Then P 1: P 2 Else P 3: P 4
    If False Then P 1: P 2 Else P 3: P 4
    If True Then If False Then P 5 Else P 6
    If False Then If True Then P 7 Else P 8
    Limits_All = Done()
End Function
