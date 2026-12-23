' Classes: when objects begin and end, members and their arguments, default members, interfaces, events, calls by name.
'== Questions
Option Explicit
Public Type Rec1
    a As Long
End Type
Public Type Rec2
    a As Thing
End Type
Public trail As String
Public numbered As Long

Public Sub Note(ByVal s As String)
    trail = trail & s & " "
End Sub
Private Function Went() As String
    Went = "$" & trail & "/" & Err.Number
    trail = ""
    Err.Clear
End Function

' ---- When objects begin and end
Private Sub LocalOnes()
    Dim a As Thing, b As Thing, c As Variant
    Set b = New Thing: Set a = New Thing: Set c = New Thing
    Note "end"
End Sub
Private Function Given() As Thing
    Set Given = New Thing
    Note "given"
End Function
Private Sub Taken(ByVal t As Thing)
    Note "taken" & t.Number
End Sub
Private Sub TakenRef(t As Thing)
    Set t = New Thing
    Note "changed"
End Sub
Private Sub AutoOne()
    Dim a As New Thing
    Note "before"
    Note "use" & a.Number
    Set a = Nothing
    Note "nothing"
    Note "again" & a.Number
    Note IIf(a Is Nothing, "none", "one")
End Sub
Private Sub Raising()
    Dim a As Thing
    Set a = New Thing
    Err.Raise 1000
End Sub
Public Function Life_All() As String
    Dim a As Thing, b As Thing, v As Variant, l(2) As Thing, c As Collection, h As Holder, i As Long
    On Error Resume Next
    numbered = 0
    Set a = New Thing: Set a = Nothing: P Went()
    Set a = New Thing: Set a = New Thing: Note "x": Set a = Nothing: P Went()
    Set a = New Thing: Set b = a: Set a = Nothing: Note "x": Set b = Nothing: P Went()
    LocalOnes: P Went()
    Given: P Went()
    Note "n" & Given().Number: P Went()
    Set a = Given(): Note "x": Set a = Nothing: P Went()
    Taken New Thing: P Went()
    Set a = New Thing: TakenRef a: Note "x": Set a = Nothing: P Went()
    AutoOne: P Went()
    Raising: P Went()
    With New Thing
        Note "with" & .Number
    End With
    Note "x": P Went()
    Set l(0) = New Thing: Set l(1) = New Thing: Set l(2) = New Thing: Erase l: P Went()
    Set v = New Thing: v = 5: P Went()
    v = Array(New Thing, New Thing): Note "x": v = Empty: P Went()
    Set c = New Collection: c.Add New Thing: c.Add New Thing: Note "x": c.Remove 1: Note "y": Set c = Nothing: P Went()
    Set h = New Holder: Set h.Child = New Thing: Note "x": Set h = Nothing: P Went()
    Set h = New Holder: Set h.Child = New Thing: Set a = h.Child: Set h = Nothing: Note "x": Set a = Nothing: P Went()
    Set a = New Thing: Set v = a: Set a = Nothing: Note "x": Set v = Nothing: P Went()
    For i = 1 To 2: Set a = New Thing: Next: Set a = Nothing: P Went()
    Set a = New Thing: Set a = a: Note "x": Set a = Nothing: P Went()
    For Each v In Array(New Thing, New Thing): Note "e" & v.Number: Next: Note "x": Set v = Nothing: P Went()
    P TypeName(New Thing): P Went()
    Life_All = Done()
End Function

Private Function MadeBox() As Several
    Set MadeBox = New Several
    MadeBox.Add New Thing: MadeBox.Add New Thing
End Function
Private Sub LeaveWith()
    With New Thing
        Note "in"
        Exit Sub
    End With
End Sub
Private Sub LeaveLoop()
    Dim v As Variant
    For Each v In Array(New Thing, New Thing)
        Note "in" & v.Number
        Exit For
    Next
    Note "out"
    Set v = Nothing
    Note "end"
End Sub
Private Sub Twice1()
    Dim v As Variant, i As Long
    For i = 1 To 2
        For Each v In Array(New Thing)
            Note "in" & v.Number
        Next
        Note "next"
    Next
    Note "end"
End Sub
Private Sub OverOwn()
    Dim v As Variant
    For Each v In MadeBox()
        Note "in" & v.Number
    Next
    Note "out"
End Sub
Private Function Ordered(ByVal a As Thing, ByVal b As Thing) As Thing
    Dim c As Thing, d As Thing
    Set d = New Thing: Set c = New Thing
    Set Ordered = New Thing
    Note "end"
End Function
Private Sub Statics()
    Static a As Thing
    Note IIf(a Is Nothing, "none", "one")
    Set a = New Thing
End Sub
Public Function Life_More() As String
    Dim a As Thing, b As Thing, v As Variant, w As Variant, r As Rec2, q As Rec2, i As Long, c As Several
    On Error Resume Next
    numbered = 0
    Call LocalOnes: P Went()
    Call Given: P Went()
    Call AutoOne: P Went()
    Call Raising: P Went()
    Call LeaveWith: P Went()
    Call LeaveLoop: P Went()
    Call Twice1: P Went()
    Call OverOwn: P Went()
    Set a = Ordered(New Thing, New Thing): Note "x": Set a = Nothing: P Went()
    Note "a" & Given().Number & "b" & Given().Number: P Went()
    If Given().Number > 0 Then Note "then"
    Note "x": P Went()
    Do While Given().Number < 27: Note "in": Loop: Note "x": P Went()
    Set v = New Thing: w = Array(v, v): Set v = Nothing: Note "x": w = Empty: P Went()
    Set r.a = New Thing: q = r: Set r.a = Nothing: Note "x": Set q.a = Nothing: P Went()
    Set r.a = New Thing: r = q: P Went()
    ReDim v(1): Set v(0) = New Thing: Set v(1) = New Thing: ReDim Preserve v(0): Note "x": ReDim v(3): P Went()
    Set v(0) = New Thing: v(0) = 5: P Went()
    Set v = New Several: v.Add New Thing: v.Add New Thing: Note "x": Set v = Nothing: P Went()
    Set a = New Thing: a.Anything = Array(a, 1): Note "x": a.Anything = Empty: Set a = Nothing: P Went()
    Set a = New Thing: Set b = New Thing: Set a.Anything = b: Set b = Nothing: Note "x": Set a = Nothing: P Went()
    With New Thing
        Set a = .Me1
    End With
    Note "x": Set a = Nothing: P Went()
    Set a = New Thing: Set a = IIf(True, a, Nothing): Note "x": Set a = Nothing: P Went()
    Set a = New Thing: v = Array(a): Set a = Nothing: For Each w In v: Note "in": Next: Set w = Nothing: Note "x": v = Empty: P Went()
    Set a = New Thing: Set v = Nothing: v = a.Number + New Thing: P Went()
    Set c = New Several: c.Add New Thing: Set a = c(1): Set c = Nothing: Note "x": Set a = Nothing: P Went()
    Life_More = Done()
End Function

Private Sub Two(ByVal a As Thing, ByVal b As Thing)
    Note "two" & a.Number & "," & b.Number
End Sub
Private Sub TwoRef(a As Thing, b As Thing)
    Note "tworef" & a.Number & "," & b.Number
End Sub
Private Sub TwoAny(ByVal a As Variant, ByVal b As Variant)
    Note "twoany" & a.Number & "," & b.Number
End Sub
Private Sub TwoAnyRef(a As Variant, b As Variant)
    Note "twoanyref" & a.Number & "," & b.Number
End Sub
Private Sub Rest(ParamArray a() As Variant)
    Note "rest" & a(0).Number & "," & a(1).Number
End Sub
Private Function Counted2(ByVal a As Thing, ByVal b As Thing) As Long
    Dim c As Thing
    Set c = New Thing
    Note "count"
    Counted2 = 2
End Function
Private Function Say(ByVal s As String) As String
    Note s
    Say = s
End Function
Private Sub LoopAndLocals()
    Dim a As Thing, b As Variant, c As Thing
    Set a = New Thing: Set c = New Thing
    For Each b In Array(New Thing): Exit For: Next
    Set b = New Thing
    Note "end"
End Sub
Private Sub HeldByLoop()
    Dim c As Collection, v As Variant
    Set c = New Collection: c.Add New Thing
    For Each v In c: Note "in": Next
    Set c = Nothing
    Note "end"
End Sub
Private Sub HeldByLoop2()
    Dim c As Collection, v As Variant
    Set c = New Collection: c.Add New Thing
    For Each v In c: Note "in": Exit For: Next
    Set c = Nothing: Set v = Nothing
    Note "end"
End Sub
Private Sub HeldByLoop3()
    Dim c As Several, v As Thing
    Set c = New Several: c.Add New Thing
    For Each v In c: Note "in": Next
    Set c = Nothing
    Note "end"
End Sub
Private Sub HeldByWith()
    Dim a As Thing
    Set a = New Thing
    With a
        Set a = Nothing
        Note "with" & .Number
    End With
    Note "end"
End Sub
Private Sub WithAndLocals()
    Dim a As Thing
    With New Thing
        Set a = New Thing
        Note "in"
        Exit Sub
    End With
End Sub
Private Sub Ref3(ByVal a As Thing, b As Thing, ByVal c As Variant)
    Dim d As Thing
    Set d = New Thing
    Set a = New Thing
    Note "ref"
End Sub
Private Sub Records()
    Dim k As Rec2, l(1) As Thing, m As Thing
    Set m = New Thing: Set l(1) = New Thing: Set l(0) = New Thing: Set k.a = New Thing
    Note "end"
End Sub
Private Sub GoOut()
    Dim a As Thing, b As Thing
    Set b = New Thing: Set a = New Thing
    On Error GoTo Out
    Err.Raise 5
Out:
    Note "out"
End Sub
Private Sub Inner()
    Dim a As Thing, b As Thing
    Set b = New Thing: Set a = New Thing
    Two New Thing, Failing()
End Sub
Private Function Failing() As Thing
    Dim c As Thing
    Set c = New Thing
    Err.Raise 5
End Function
Public Function Life_Order() As String
    Dim a As Thing, b As Thing, v As Variant, c As Collection
    On Error Resume Next
    trail = "": numbered = 0
    Two New Thing, New Thing: P Went()
    TwoRef New Thing, New Thing: P Went()
    TwoAny New Thing, New Thing: P Went()
    TwoAnyRef New Thing, New Thing: P Went()
    Rest New Thing, New Thing: P Went()
    Two Given(), New Thing: P Went()
    Two New Thing, Given(): P Went()
    Two Given(), Given(): P Went()
    Note "n" & Counted2(New Thing, New Thing) & Say("said"): P Went()
    Note "n" & Counted2(Given(), Given()) & Say("said"): P Went()
    Call LoopAndLocals: P Went()
    Call HeldByLoop: P Went()
    Call HeldByLoop2: P Went()
    Call HeldByLoop3: P Went()
    Call HeldByWith: P Went()
    Call WithAndLocals: P Went()
    Ref3 New Thing, New Thing, New Thing: P Went()
    Set a = New Thing: Ref3 a, a, a: Note "x": Set a = Nothing: P Went()
    Call Records: P Went()
    Call GoOut: P Went()
    Call Inner: P Went()
    Set c = New Collection: c.Add New Thing: c.Add New Thing: Set a = c(2): c.Remove 2: Note "x": Set a = Nothing: Note "y": Set c = New Collection: P Went()
    Set v = Given().Me1: Note "x": Set v = Nothing: P Went()
    v = Array(New Thing, Array(New Thing, New Thing)): Note "x": v = 5: P Went()
    Life_Order = Done()
End Function
Private Sub Kinds()
    ' Excel ends them in the order in which it finds their names, by letters from i on: they are declared so
    Dim j As Variant, k As Rec2, l() As Thing, m(1) As Thing, n As Thing, o As Collection, p As New Thing, a(1) As Variant, b() As Variant, c As Object, d(1) As Rec2, e As Several
    Note "j" & Fresh(j) & " k" & Fresh(k.a) & " d" & Fresh(d(0).a)
    ReDim l(0): ReDim b(0)
    Note "l" & Fresh(l(0)) & " m" & Fresh(m(0)) & " n" & Fresh(n)
    Set o = New Collection: o.Add New Thing: Note "o" & o(1).Number
    Note "p" & p.Number & " a" & Fresh(a(0)) & " b" & Fresh(b(0)) & " c" & Fresh(c)
    Set e = New Several: e.Add New Thing
    Note "end"
End Sub
Private Function Fresh(t As Variant) As Long
    Set t = New Thing
    Fresh = numbered
End Function
Private Sub Kinds2(ByVal i As Variant, ByVal j As Thing, k As Variant, l As Thing, ParamArray m() As Variant)
    Dim n As Thing, o As Variant
    Set i = New Thing: Set j = New Thing: Set n = New Thing: Set o = New Thing
    Note "end"
End Sub
Private Function Kinds3() As Variant
    Dim a As Thing, v As Variant
    Set a = New Thing
    With New Thing
        For Each v In Array(New Thing)
            Kinds3 = Array(New Thing)
            Exit Function
        Next
    End With
End Function
Private Sub Statics2()
    Static s As Thing
    Dim a As Thing
    Set s = New Thing: Set a = New Thing
    Note "end"
End Sub
Private Sub ClearsWhileLooping()
    Dim c As Collection, v As Variant
    Set c = New Collection: c.Add New Thing: c.Add New Thing
    For Each v In c
        Set c = Nothing
        Note "in" & v.Number
    Next
    Note "end"
End Sub
Private Function MadeList() As Collection
    Set MadeList = New Collection
    MadeList.Add New Thing
End Function
Private Sub OverList()
    Dim v As Variant
    For Each v In MadeList()
        Note "in" & v.Number
    Next
    Note "end"
End Sub
Private Sub OverItems()
    Dim v As Variant, h As New Holder
    For Each v In h.Things
        Note "in" & v.Number
    Next
    Note "end"
End Sub
Private Sub WithGiven()
    With Given()
        Note "with" & .Number
    End With
    Note "end"
End Sub
Public Function Life_Kinds() As String
    Dim h As New Holder, o As Object, v As Variant
    On Error Resume Next
    trail = "": numbered = 0
    Call Kinds: P Went()
    Kinds2 New Thing, New Thing, New Thing, New Thing, New Thing, New Thing: P Went()
    v = Kinds3(): Note "x": v = Empty: P Went()
    Call Statics2: Call Statics2: P Went()
    Call ClearsWhileLooping: P Went()
    Call OverList: P Went()
    Call OverItems: P Went()
    Call WithGiven: P Went()
    trail = "": Set o = h
    h.Two New Thing, New Thing: P Went()
    o.Two New Thing, New Thing: P Went()
    o.Two Given(), New Thing: P Went()
    o.Two New Thing, Given(): P Went()
    h.Both(New Thing, New Thing) = 5: P Went()
    o.Both(New Thing, New Thing) = 5: P Went()
    Set h.Child = New Thing: Set h.Child = New Thing: P Went()
    Set v = h.Same(New Thing): Note "x": Set v = Nothing: P Went()
    Set h.Child = Nothing: P Went()
    Life_Kinds = Done()
End Function
Private Sub Order1(ByVal a As Variant, ByVal b As Variant, ByVal c As Variant)
    Note "order"
End Sub
Private Function One(ByVal s As String) As Long
    Note s
    One = 1
End Function
Public Function Life_Errors() As String
    Dim z As Long, s As String
    On Error Resume Next
    trail = "": s = "x"
    ' which argument's error comes first: they are worked out from the last on
    Order1 1 / z, CLng(s), 1: P Err.Number
    Order1 CLng(s), 1 / z, 1: P Err.Number
    Order1 1 / z, -s, One("one"): P Went(): P Err.Number
    Order1 One("one"), 1 / z, One("two"): P Went()
    Order1 One("one"), One("two"), 1 / z: P Went()
    Life_Errors = Done()
End Function
Public Function Life_Quit() As String
    Dim a As Thing
    On Error Resume Next
    trail = "": numbered = 0
    Set a = New Thing: a.Quit a: Note "x": P Went()
    Life_Quit = Done()
End Function
Public Function Error_InTerminate() As String
    Dim b As BadEnd
    On Error Resume Next
    Set b = New BadEnd
    P Err.Number
    Set b = Nothing
    P Err.Number
    Error_InTerminate = Done()
End Function
Public Function Error_InInitialize() As String
    Dim b As BadStart, c As New BadStart, v As Variant
    On Error Resume Next
    Set b = New BadStart
    P Err.Number & (b Is Nothing)
    v = c.X
    P Err.Number
    P v
    Error_InInitialize = Done()
End Function

Private Function Three(ByVal a As Variant, ByVal b As Variant, ByVal c As Variant) As Collection
    Set Three = New Collection
    Three.Add a: Three.Add b: Three.Add c
End Function
' A loop does not keep the collection of a variable.
Public Function Life_Loop() As String
    Dim c As Collection, d As Collection, v As Variant, s As String, t As Thing
    On Error Resume Next
    Set c = Three(1, 2, 3): For Each v In c: s = s & v: Set c = Nothing
    Next: P s: s = ""
    Set c = Three(1, 2, 3): For Each v In c: s = s & v: Set c = Three(4, 5, 6)
    Next: P s: s = ""
    Set c = Three(1, 2, 3): Set d = c: For Each v In c: s = s & v: Set c = Nothing
    Next: P s: s = ""
    Set c = Three(1, 2, 3): For Each v In c: s = s & v: If v = 2 Then Set c = Three(4, 5, 6)
    Next: P s: s = ""
    Set c = Three(New Thing, New Thing, New Thing): For Each v In c: Note "v" & v.Number: Set c = Nothing: Note "x"
    Next: Note "y": Set v = Nothing: P Went()
    Set c = Three(New Thing, New Thing, New Thing): For Each t In c: Note "t" & t.Number: c.Remove 1: Note "x"
    Next: Note "y": Set c = Nothing: Set t = Nothing: P Went()
    For Each v In Three(1, 2, 3): s = s & v: Next: P s
    Life_Loop = Done()
End Function

' ---- Members
Private Sub ChangeL(l As Long)
    l = l + 1
End Sub
Private Sub ChangeV(v As Variant)
    v = "changed"
End Sub
Private Function AsText(ByVal s As String) As String
    AsText = "<" & s & ">"
End Function
Private Function AsVariant(v As Variant) As String
    AsVariant = TypeName(v)
End Function
Private Function AsLong(ByVal l As Long) As Long
    AsLong = l * 2
End Function
Public Function Member_All() As String
    Dim t As Thing, o As Object, v As Variant, r As Variant, b As Box, i As Long
    On Error Resume Next
    Set t = New Thing: Set o = t: trail = ""
    t.Number = 5: ChangeL t.Number: P t.Number: ChangeV t.Number: P t.Number
    t.Open1 = 7: ChangeL t.Open1: P t.Open1: ChangeV t.Open1: P t.Open1
    ChangeV t.Anything: P t.Anything
    t.Number = "12": P t.Number: t.Number = "x": P t.Number: t.Open1 = "x": P t.Open1: t.Open1 = "13": P t.Open1
    P o.Number: o.Number = 6: P t.Number: o.Open1 = 8: P t.Open1: o.Open1 = "x": P t.Open1
    r = Empty: r = o.Nope: P r
    o.Nope = 5: P 0
    r = Empty: r = o.Hidden: P r
    r = Empty: r = o.Hidden2(): P r
    r = Empty: r = o.Friendly(): P r
    P t.Friendly()
    o.ReadOnly = 5: P 0
    r = Empty: r = o.WriteOnly: P r
    r = Empty: r = o.Add2(1): P r
    r = Empty: r = o.Add2(1, 2, 3): P r
    r = Empty: r = o.Add2(1, 2): P r
    r = Empty: r = o.Add2(b:=1, a:=2): P r
    r = Empty: r = o.Add2(a:=1, c:=2): P r
    r = Empty: r = o.Add2("x", 2): P r
    r = Empty: r = o.Number(1): P r
    r = Empty: r = o.DoIt: P r
    o.DoIt 5: P 0
    r = Empty: r = o.DoIt(5): P r
    r = Empty: r = o.Items(1): P r
    r = Empty: r = t.Items(1): P r
    r = Empty: r = t.Items()(1): P r
    r = Empty: r = t.Record1().a: P r
    r = Empty: r = t.Counted: P r: r = t.Counted: P r
    Set b = New Box
    b(1) = "one": b.Item(2) = "two": P b(1): P b.Item(2): P b(3): P b!key: b!key = 5: P b!key: P b("key")
    Set o = b
    o(1) = "uno": P o(1): P o!key: P o.Item(2): o.Item(2) = 9: P o.Item(2)
    Set v = b: v(1) = "ein": P v(1)
    For Each r In b: Note r: Next: P Went()
    For Each r In o: Note r: Next: P Went()
    Set b.Thing1 = t: P b.Thing1.Number: Set b.Thing1 = Nothing: P b.Thing1 Is Nothing: b.Thing1.Number = 5: P 0
    Set b.Either = t: P Went(): b.Either = 5: P Went()
    P b.Many(1, 2, 3): P b.Many(): P b.Prop2(1, 2): b.Prop2(1, 2) = 3: P Went(): b.Prop2(1) = 3: P Went()
    Member_All = Done()
End Function
Public Function Member_OfNew() As String
    Dim x As Variant
    x = (New Thing).Counted: P x
    Member_OfNew = Done()
End Function
Public Function Member_NewIs() As String
    If New Thing Is Nothing Then P "no" Else P "yes"
    Member_NewIs = Done()
End Function
Public Function Member_NoDefault() As String
    Dim t As Thing, b As Box, r As Variant
    On Error Resume Next
    Set t = New Thing: Set b = New Box: trail = ""
    b.Either = t: P Went()
    r = t: P r
    P t & "x"
    r = Empty: r = t + 1: P r
    r = Empty: r = (t = 1): P r
    Member_NoDefault = Done()
End Function
Public Function Member_LetForSet() As String
    Dim t As Thing, b As Box
    On Error Resume Next
    Set t = New Thing: Set b = New Box
    b.Thing1 = t: P 0
    Member_LetForSet = Done()
End Function
Public Function Default_Len() As String
    Dim d As Deft
    Set d = New Deft: d = 12
    P Len(d)
    Default_Len = Done()
End Function
Public Function Default_LenLate() As String
    Dim o As Object, v As Variant
    On Error Resume Next
    Set o = New Deft: o = 12: Set v = o
    P Len(o)
    Default_LenLate = Done()
End Function
Public Function Default_All() As String
    Dim d As Deft, o As Object, v As Variant, r As Variant, s As String, l As Long, d2 As Deft, c As New Collection
    On Error Resume Next
    Set d = New Deft: Set o = d: Set v = d
    d = 5: P d.Value: P d: P d + 1: P d & "x": P d = 5: P -d: P Not d: P o: P o + 1: P v = 5
    o = 6: P d.Value: v = 7: P v: P d.Value
    Set v = d: s = d: P s: s = v: P s: l = d: P l: d = "abc": l = d: P l: P s & d
    r = d: P r: r = Array(d): P TypeName(r(0))
    P AsText(d): P AsVariant(d): d = 21: P AsLong(d): P AsLong(o): P AsLong(v): ChangeL (d): P d.Value: ChangeV d: P d.Value: P TypeName(d)
    Set d = New Deft: d = 12: Set o = d: Set v = d
    P CStr(d): P Left(d, 1): P IsNumeric(d): P IsEmpty(d): P IsNull(d): P IsDate(d): P IsError(d): P IsArray(d): P IsObject(d): P VarType(d): P VarType(o): P TypeName(d): P Abs(d): P Str(d): P Val(d): P Format(d, "0.0"): P Hex(d): P Sgn(d): P Int(d): P Round(d, 1): P CInt(d): P CVar(d): P TypeName(CVar(d)): P IIf(True, d, 1): P TypeName(IIf(True, d, 1)): P TypeName(Choose(1, d)): P Asc(d): P Mid(d, 2): P UCase(d): P Trim(d): P Replace(d, "1", "3"): P Year(d): P Join(Array(d, d), "-"): P IsMissing(d)
    P TypeName(d.Value): P d < 13: P d > d: P d = d: P d Is d: P d Like "1*": P d ^ 2: P d Mod 5: P d \ 5
    If d Then P 1 Else P 2
    Select Case d
        Case 12: P "12"
        Case Else: P "else"
    End Select
    For l = d To d + 2: Next: P l
    c.Add d: P TypeName(c(1)): c.Add d.Value: P TypeName(c(2))
    Set d2 = d: P d2 Is d: d2 = 99: P d: Set d2 = Nothing: d2 = 5: P 0: r = Empty: r = d2: P r
    Default_All = Done()
End Function

' ---- Interfaces
Public Function Interface_All() As String
    Dim s As Shape, c As Disc, o As Object, r As Variant
    On Error Resume Next
    Set c = New Disc: Set s = c: c.Radius = 2
    P s.Area: P s.Name: s.Width = 5: P s.Width: P Went(): P s Is c: P TypeName(s): P TypeOf s Is Disc: P TypeOf s Is Shape: P TypeOf c Is Shape: P TypeOf s Is Thing: P TypeOf s Is Object
    Set o = s: P TypeName(o): r = Empty: r = o.Area: P r: r = Empty: r = o.Radius: P r: r = Empty: r = o.Shape_Area: P r
    Set s = New Thing: P s Is c
    Set s = Nothing: Set s = o: P s.Area: Set c = s: P c.Radius
    s.Scale2 3: P c.Radius: P s.Scale2(2)
    Set s = New Shape: P s.Area: P TypeName(s): P TypeOf s Is Disc
    Set c = s: P c.Radius
    Interface_All = Done()
End Function

' ---- Events
Public Function Event_All() As String
    Dim src As Source1, k As Sink, k2 As Sink, n As Long
    On Error Resume Next
    Set src = New Source1: Set k = New Sink: k.Name = "k": Set k.Watched = src: src.Fire 1: P Went()
    P src.Cancelled: src.Fire 5: P src.Cancelled: P Went()
    Set k2 = New Sink: k2.Name = "k2": Set k2.Watched = src: src.Fire 2: P Went()
    src.Fire 100: P src.Cancelled: P Went()
    Set k2 = Nothing: src.Fire 3: P Went()
    Set k.Watched = Nothing: src.Fire 4: P Went()
    src.Plain1: P Went()
    Set k.Watched = src
    k.Watched.Fire 7: P Went()
    Set k.Watched = New Source1: src.Fire 8: P Went()
    k.Watched.Fire 9: P Went()
    Event_All = Done()
End Function
Public Function Event_Error() As String
    Dim src As Source1, k As Sink
    On Error Resume Next
    Set src = New Source1: Set k = New Sink: k.Name = "k": Set k.Watched = src
    src.Fire -2: P Went()
    src.Fire -1: P Went()
    Event_Error = Done()
End Function

' ---- Calls by name
Public Function Name_All() As String
    Dim t As Thing, b As Box, r As Variant, d As New Deft
    On Error Resume Next
    Set t = New Thing: Set b = New Box: trail = ""
    r = Empty: r = CallByName(t, "Add2", VbMethod, 1, 2): P r
    r = Empty: r = CallByName(t, "add2", VbMethod, "3", 4): P r
    CallByName t, "Number", VbLet, 9: P t.Number
    r = Empty: r = CallByName(t, "Number", VbGet): P r
    r = Empty: r = CallByName(t, "Number", VbMethod): P r
    r = Empty: r = CallByName(t, "Add2", VbGet, 1, 2): P r
    r = Empty: r = CallByName(t, "Number", VbGet Or VbMethod): P r
    CallByName t, "Open1", VbLet, 3: P t.Open1
    r = Empty: r = CallByName(t, "Open1", VbGet): P r
    CallByName b, "Thing1", VbSet, t: P b.Thing1 Is t
    CallByName b, "Either", VbLet, 5: P Went()
    CallByName b, "Item", VbLet, 1, "x": P b(1)
    r = Empty: r = CallByName(t, "Nope", VbMethod): P r
    r = Empty: r = CallByName(t, "Hidden", VbGet): P r
    r = Empty: r = CallByName(t, "Add2", VbMethod, 1): P r
    r = Empty: r = CallByName(t, "Add2", VbMethod, 1, 2, 3): P r
    r = Empty: r = CallByName(t, "DoIt", VbMethod): P r
    r = Empty: r = CallByName(Nothing, "DoIt", VbMethod): P r
    r = Empty: r = CallByName(t, "", VbMethod): P r
    r = Empty: r = CallByName(t, "Number", 3): P r
    r = Empty: r = CallByName(t, "Number", 0): P r
    r = Empty: r = CallByName(t, "Number", 16): P r
    Name_All = Done()
End Function

' ---- Objects nothing is known of
Public Function Late_All() As String
    Dim r As Variant, c As Object
    On Error Resume Next
    Set c = New Collection
    r = Empty: r = c.Count: P r
    c.Count = 5: P 0
    c.Nope: P 0
    r = Empty: r = c.Count(1): P r
    c.Add: P 0
    c.Add 1, 2, 3, 4, 5: P 0
    c.Add Itm:=5: P 0
    c.Add Item:=5, Key:="k": P c("k")
    r = Empty: r = c.Item: P r
    r = Empty: r = c.Item(1, 2): P r
    r = Empty: r = c(1): P r
    r = Empty: r = c.Item("k"): P r
    r = Empty: r = c!k: P r
    r = Empty: r = c.Add(5): P r
    r = Empty: r = c.Remove(1): P r
    Set c = Nothing: r = Empty: r = c.Count: P r
    r = Empty: r = Err.Nope: P r
    Late_All = Done()
End Function
'== Thing class
Option Explicit
Private mine As Long
Private times As Long
Public Open1 As Long
Public Anything As Variant
Private Hidden As Long
Private Sub Class_Initialize()
    numbered = numbered + 1
    mine = numbered
    Note "I" & mine
End Sub
Private Sub Class_Terminate()
    Note "T" & mine
End Sub
Public Property Get Number() As Long
    Number = mine
End Property
Public Property Let Number(ByVal n As Long)
    mine = n
End Property
Private Function Hidden2() As Long
    Hidden2 = 5
End Function
Friend Function Friendly() As Long
    Friendly = 6
End Function
Public Property Get ReadOnly() As Long
    ReadOnly = 1
End Property
Public Property Let WriteOnly(ByVal n As Long)
End Property
Public Function Add2(ByVal a As Long, ByVal b As Long) As Long
    Add2 = a * 10 + b
End Function
Public Sub DoIt()
End Sub
Public Sub Quit(t As Thing)
    Set t = Nothing
    Note "quit" & mine
End Sub
Public Function QuitF(t As Thing) As String
    Set t = Nothing
    Note "quit" & mine
    QuitF = "q"
End Function
Public Property Get Me1() As Thing
    Set Me1 = Me
End Property
Public Function Items() As Variant
    Items = Array(5, 6, 7)
End Function
Friend Function Record1() As Rec1
    Record1.a = 8
End Function
Public Function Counted() As Long
    Static n As Long
    n = n + 1
    Counted = n
End Function
'== Several class
Option Explicit
Private all As New Collection
Private Sub Class_Terminate()
    Note "TS"
End Sub
Public Sub Add(ByVal t As Thing)
    all.Add t
End Sub
Public Property Get Item(ByVal i As Long) As Thing
Attribute Item.VB_UserMemId = 0
    Set Item = all(i)
End Property
Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
    Set NewEnum = all.[_NewEnum]
End Property
'== BadEnd class
Private Sub Class_Terminate()
    Err.Raise 1234
End Sub
'== BadStart class
Public X As Long
Private Sub Class_Initialize()
    X = 7
    Err.Raise 1234
End Sub
'== Holder class
Option Explicit
Public Child As Thing
Private Sub Class_Initialize()
    Note "HI"
End Sub
Private Sub Class_Terminate()
    Note "HT"
End Sub
Public Sub Two(ByVal a As Thing, ByVal b As Thing)
    Note "two" & a.Number & "," & b.Number
End Sub
Public Property Let Both(ByVal a As Thing, ByVal b As Thing, ByVal v As Variant)
    Note "both" & a.Number & "," & b.Number & "=" & v
End Property
Public Function Same(ByVal a As Thing) As Thing
    Set Same = a
End Function
Public Property Get Things() As Variant
    Things = Array(New Thing, New Thing)
End Property
'== Box class
Option Explicit
Private kept As New Collection
Private one As Thing
Public Property Get Item(ByVal key As Variant) As Variant
Attribute Item.VB_UserMemId = 0
    On Error Resume Next
    Item = "none"
    Item = kept(CStr(key))
End Property
Public Property Let Item(ByVal key As Variant, ByVal v As Variant)
    On Error Resume Next
    kept.Remove CStr(key)
    kept.Add v, CStr(key)
End Property
Public Function NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    Set NewEnum = kept.[_NewEnum]
End Function
Public Property Get Thing1() As Thing
    Set Thing1 = one
End Property
Public Property Set Thing1(ByVal t As Thing)
    Set one = t
End Property
Public Property Let Either(ByVal v As Variant)
    Note "let" & TypeName(v)
End Property
Public Property Set Either(ByVal v As Variant)
    Note "set" & TypeName(v)
End Property
Public Property Get Prop2(ByVal a As Long, Optional ByVal b As Long = 7) As Long
    Prop2 = a * 10 + b
End Property
Public Property Let Prop2(ByVal a As Long, Optional ByVal b As Long = 7, ByVal v As Long)
    Note "prop2 " & a & b & v
End Property
Public Function Many(ParamArray p() As Variant) As Long
    Many = UBound(p) + 1
End Function
'== Deft class
Option Explicit
Private v As Variant
Public Property Get Value() As Variant
Attribute Value.VB_UserMemId = 0
    Value = v
End Property
Public Property Let Value(ByVal x As Variant)
Attribute Value.VB_UserMemId = 0
    v = x
End Property
'== Shape class
Option Explicit
Public Width As Long
Public Function Area() As Double
    Area = -1
End Function
Public Property Get Name() As String
End Property
Public Function Scale2(ByVal by As Double) As Double
End Function
'== Disc class
Option Explicit
Implements Shape
Public Radius As Double
Private wide As Long
Private Function Shape_Area() As Double
    Shape_Area = Radius * Radius * 3
End Function
Private Property Get Shape_Name() As String
    Shape_Name = "circle"
End Property
Private Function Shape_Scale2(ByVal by As Double) As Double
    Radius = Radius * by
    Shape_Scale2 = Radius
End Function
Private Property Get Shape_Width() As Long
    Note "getwidth"
    Shape_Width = wide
End Property
Private Property Let Shape_Width(ByVal RHS As Long)
    Note "letwidth"
    wide = RHS + 1
End Property
'== Source1 class
Option Explicit
Public Event Changed(ByVal n As Long, Cancel As Boolean)
Public Event Plain()
Public Cancelled As Boolean
Public Sub Fire(ByVal n As Long)
    Dim c As Boolean
    RaiseEvent Changed(n, c)
    Cancelled = c
    Note "fired" & n
End Sub
Public Sub Plain1()
    RaiseEvent Plain
End Sub
'== Sink class
Option Explicit
Public WithEvents Watched As Source1
Public Name As String
Private Sub Watched_Changed(ByVal n As Long, Cancel As Boolean)
    Note Name & ":" & n & IIf(Cancel, "c", "")
    If n = 5 Or n = 100 And Name = "k" Then Cancel = True
    If n = -1 Then Err.Raise 1234
    If n = -2 Then
        On Error Resume Next
        Err.Raise 1235
        Note "err" & Err.Number
        Watched.Fire -3
    End If
End Sub
Private Sub Watched_Plain()
    Note Name & ":plain"
End Sub
