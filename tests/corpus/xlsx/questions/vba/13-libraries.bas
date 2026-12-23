' Libraries: Collection, Dictionary, regular expressions, lists of .NET, streams of ADODB in memory.
'== Questions
Option Explicit
Private Function Keyed(c As Object) As String
    Dim v As Variant
    For Each v In c: Keyed = Keyed & Show(v) & ",": Next
End Function
Private Function Numbered(ParamArray items() As Variant) As Collection
    Dim v As Variant
    Set Numbered = New Collection
    For Each v In items: Numbered.Add v, "k" & v: Next
End Function

' ---- Collection
Public Function Coll_Basics() As String
    Dim c As New Collection, r As Variant, i As Long
    On Error Resume Next
    P c.Count: P c(1): P c.Item(1): P c("a"): c.Remove 1: P 0: c.Remove "a": P 0
    c.Add "one": c.Add 2, "two": c.Add Empty, "e": c.Add Null: c.Add Array(1, 2), "arr": P c.Count
    P c(1): P c(2): P c("two"): P c("TWO"): P c("Two"): P c(3): P c(4): P c(5)(1): P c("arr")(0): P c(6): P c(0): P c(-1)
    P c(1.4): P c(1.5): P c(2.5): P c("2"): P c("1"): P c(True): P c(Null): P c(Empty): P c(CVErr(5)): P c(CDate(2)): P c(CCur(2)): P c(CDec(2)): P c(CByte(2)): P c(1E+20): P c(Array(1)): P c(c): P c(2147483648#)
    c.Add 5, "two": P 0: c.Add 5, "TWO": P 0: c.Add 5, "": P 0: c.Add 6, "": P 0: P c("")
    c.Add 5, 5: P 0: c.Add 5, Null: P 0: c.Add 5, Empty: P 0: c.Add 5, True: P 0: c.Add 5, Array(1): P 0: c.Add 5, #1/2/2000#: P 0: P c.Count
    c.Add 5, " x ": P c("x"): P c(" x "): P c(" X ")
    Set c = Numbered(1, 2, 3, 4): P Keyed(c)
    c.Remove 2: P Keyed(c): c.Remove "k3": P Keyed(c): c.Remove "K1": P Keyed(c): c.Remove 1: P c.Count: c.Remove 1: P 0
    c.Add 5, "k1": P c("k1"): c.Remove "nope": P 0: c.Remove 0: P 0: c.Remove Null: P 0: c.Remove 1.5: P 0
    Coll_Basics = Done()
End Function
Public Function Coll_Places() As String
    Dim c As Collection
    On Error Resume Next
    Set c = Numbered(1, 2, 3)
    c.Add 9, , 1: P Keyed(c): c.Add 8, , , 1: P Keyed(c): c.Add 7, "k7", "k3": P Keyed(c): c.Add 6, Before:=99: P 0: c.Add 6, Before:=0: P 0: c.Add 6, After:=0: P 0: P Keyed(c)
    c.Add 6, After:=c.Count: P Keyed(c): c.Add 6, After:="k7": P Keyed(c): c.Add 6, Before:="nope": P 0: c.Add 6, , 1, 1: P 0: c.Add 6, Before:=1.5: P Keyed(c): c.Add 6, After:=Null: P 0: c.Add 6, Before:="2": P Keyed(c): c.Add 6, , "", 1: P 0
    c.Add 6, "k1", 1: P 0: P Keyed(c): P c("k1")
    Coll_Places = Done()
End Function
Public Function Coll_Each() As String
    Dim c As Collection, v As Variant, s As String, n As Long, w As Variant
    On Error Resume Next
    Set c = Numbered(1, 2, 3, 4)
    For Each v In c: s = s & v: If v = 2 Then c.Remove "k2"
    Next: P s: s = ""
    For Each v In c: s = s & v: If v = 3 Then c.Remove 1
    Next: P s: s = ""
    For Each v In c: s = s & v: If v = 3 Then c.Remove "k4"
    Next: P s: s = ""
    For Each v In c: s = s & v: n = n + 1: If n < 4 Then c.Add n + 10
    Next: P s: s = "": n = 0
    For Each v In c: s = s & v: n = n + 1: If n = 2 Then c.Add 50, Before:=1
    Next: P s: s = "": n = 0
    Set c = Numbered(1, 2, 3)
    For Each v In c: For Each w In c: s = s & v & w & " ": Next: Next: P s: s = ""
    For Each v In c: v = 5: Next: P Keyed(c)
    For Each v In c: s = s & v: c.Remove 1: Next: P s: s = "": P c.Count
    Coll_Each = Done()
End Function
Public Function Coll_Objects() As String
    Dim c As New Collection, d As Collection, v As Variant, o As Object
    On Error Resume Next
    Set d = New Collection: c.Add d, "d": c.Add Nothing, "n"
    P TypeName(c("d")): P c("d").Count: c("d").Add 5: P d.Count: P c("d")(1): P c("n") Is Nothing: P IsObject(c(1)): v = c(1): P TypeName(v): Set v = c(1): P TypeName(v)
    c.Add 5: Set v = c(3): P TypeName(v)
    P TypeName(c): P IsObject(c): Set o = c: P o.Count: P o(3): P o.Item("d").Count: P o!d.Count: P c!d.Count
    Set c = Nothing: P c.Count
    Coll_Objects = Done()
End Function

Public Function Coll_LetItem() As String
    Dim c As New Collection
    On Error Resume Next
    c.Add 5: c(1) = 6: P c(1)
    Coll_LetItem = Done()
End Function
Public Function Coll_SetItem() As String
    Dim c As New Collection
    On Error Resume Next
    c.Add 5: Set c(1) = c: P TypeName(c(1))
    Coll_SetItem = Done()
End Function
Public Function Coll_LateItem() As String
    Dim c As Object
    On Error Resume Next
    Set c = New Collection: c.Add 5: c(1) = 6: P c(1): Set c(1) = c: P 0: c.Item(1) = 7: P c(1): c.Count = 5: P 0
    Coll_LateItem = Done()
End Function

Public Function Coll_Empty() As String
    Dim c As New Collection, r As Variant
    On Error Resume Next
    r = c(1): P 0
    r = c(0): P 0
    r = c(-1): P 0
    r = c("a"): P 0
    r = c.Item(1): P 0
    c.Remove 1: P 0
    c.Remove 0: P 0
    c.Remove "a": P 0
    c.Remove Null: P 0
    c.Add 1, , 1: P 0
    c.Add 1, , , 1: P 0
    c.Add 1, , "a": P 0
    c.Add 1, , 0: P 0
    c.Add 1: r = c(2): P 0
    r = c(0): P 0
    c.Remove 2: P 0
    c.Remove 0: P 0
    r = c("a"): P 0
    c.Remove "a": P 0
    Coll_Empty = Done()
End Function
Private Sub Same2(ByVal x As String, ByVal y As String)
    Dim c As New Collection, d As Object, s As String, v As Variant
    On Error Resume Next
    Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = 1
    s = IIf(StrComp(x, y, vbTextCompare) = 0, "S", "-")
    c.Add 1, x: Err.Clear: v = Empty: v = c(y): s = s & IIf(IsEmpty(v), "-", "C"): Err.Clear
    d.Add x, 1: s = s & IIf(d.Exists(y), "D", "-"): Err.Clear
    P s
End Sub
Public Function Coll_Same() As String
    Same2 "a-b", "ab"
    Same2 "a" & ChrW(173) & "b", "ab"
    Same2 "co-op", "coop"
    Same2 "a'b", "ab"
    Same2 "a" & ChrW(0) & "b", "ab"
    Same2 ChrW(228), "a" & ChrW(776)
    Same2 ChrW(233), "e" & ChrW(769)
    Same2 ChrW(339), "oe"
    Same2 ChrW(230), "ae"
    Same2 ChrW(254), "th"
    Same2 ChrW(307), "ij"
    Same2 ChrW(178), "2"
    Same2 ChrW(9312), "1"
    Same2 ChrW(-143), ChrW(12450)
    Same2 ChrW(12354), ChrW(12450)
    Same2 ChrW(-118) & ChrW(-98), ChrW(12496)
    Same2 ChrW(-1279), "fi"
    Same2 ChrW(8547), "IV"
    Same2 ChrW(8451), ChrW(176) & "C"
    Same2 ChrW(962), ChrW(963)
    Same2 ChrW(304), "i"
    Same2 ChrW(305), "i"
    Same2 ChrW(8490), "k"
    Same2 ChrW(8491), ChrW(229)
    Same2 ChrW(454), "d" & ChrW(382)
    Same2 ChrW(8230), "..."
    Same2 ChrW(189), "1/2"
    Same2 "a" & ChrW(8203) & "b", "ab"
    Same2 "a" & ChrW(8201) & "b", "a b"
    Same2 "a" & ChrW(9) & "b", "a b"
    Same2 ChrW(8722), "-"
    Same2 ChrW(8208), "-"
    Same2 ChrW(8217), "'"
    Same2 ChrW(273), "d"
    Same2 ChrW(322), "l"
    Same2 ChrW(248), "o"
    Same2 ChrW(383), "s"
    Same2 ChrW(223), "ss"
    Same2 ChrW(7838), ChrW(223)
    Same2 ChrW(-223), "a"
    Same2 ChrW(-223), ChrW(-191)
    Same2 ChrW(160), " "
    Same2 ChrW(453), ChrW(454)
    Same2 ChrW(937), ChrW(8486)
    Same2 ChrW(454), "dz" & ChrW(780)
    Same2 ChrW(304), "i" & ChrW(775)
    Same2 ChrW(457), "lj"
    Same2 ChrW(197), "A" & ChrW(778)
    Same2 ChrW(-10916), ChrW(4370) & ChrW(4449) & ChrW(4523)
    Same2 ChrW(12288), " "
    Same2 ChrW(12532), ChrW(12358) & ChrW(12443)
    Same2 ChrW(12364), ChrW(12363) & ChrW(12441)
    Same2 "~", ChrW(732)
    Same2 ChrW(166), "|"
    Same2 ChrW(700) & "n", ChrW(329)
    Same2 ChrW(931), ChrW(962)
    Same2 ChrW(920), ChrW(1012)
    Same2 ChrW(946), ChrW(976)
    Same2 ChrW(7835), ChrW(7777)
    Same2 "", ChrW(8203)
    Same2 "", ChrW(173)
    Coll_Same = Done()
End Function
Public Function Coll_Keys() As String
    Dim c As Collection, k As Variant, r As Variant
    On Error Resume Next
    For Each k In Array(5, 5&, 5#, 5!, CByte(5), CCur(5), CDec(5), True, False, 0, Null, Empty, #1/2/2000#, CVErr(5), Array(1), New Collection, "", " ")
        Set c = New Collection: c.Add "x", k: P 0: P c.Count: c.Add "y", k: P 0: P c.Count: r = Empty: r = c("5"): P r
        r = Empty: r = c(k): P r
    Next
    Set c = New Collection: c.Add 1, "": c.Add 2, 5: P 0: P c.Count: c.Add 2, 6&: P 0: P c.Count
    Set c = New Collection: c.Add 1, "": c.Add 2, "a": c.Add 2, 7: P 0: P c.Count: c.Remove "": c.Add 2, 7: P 0: P c.Count: c.Add 2, 8: P 0: P c.Count
    Set c = New Collection: c.Add 1, "Ä": c.Add 2, "ä": P 0: P c("ä"): c.Add 3, "ß": P c("SS"): P c(ChrW(7838)): c.Add 4, "a" & Chr(0) & "b": P c("a" & Chr(0) & "B"): P c("a"): c.Add 5, "a b": P c("a" & ChrW(160) & "b"): c.Add 6, ChrW(65313): P c("a"): P c(ChrW(65345)): P c("x" & "")
    Coll_Keys = Done()
End Function
Public Function Coll_Walk() As String
    Dim c As Collection, v As Variant, s As String, n As Long, w As Variant, i As Long
    On Error Resume Next
    Set c = Numbered(1, 2, 3, 4): For Each v In c: s = s & v: If v = 2 Then c.Remove "k3"
    Next: P s: s = ""
    Set c = Numbered(1, 2, 3, 4): For Each v In c: s = s & v: If v = 2 Then c.Remove "k3": c.Remove "k4"
    Next: P s: s = ""
    Set c = Numbered(1, 2, 3): For Each v In c: s = s & v: If v = 2 Then c.Add 9
    Next: P s: s = ""
    Set c = Numbered(1, 2, 3): For Each v In c: s = s & v: If v = 2 Then c.Add 9, After:=2
    Next: P s: s = ""
    Set c = Numbered(1, 2, 3): For Each v In c: s = s & v: If v = 2 Then c.Add 9, Before:=3
    Next: P s: s = ""
    Set c = Numbered(1, 2, 3): For Each v In c: s = s & v: If v = 2 Then c.Add 9, Before:=2
    Next: P s: s = ""
    Set c = Numbered(1, 2, 3): For Each v In c: s = s & v: If v = 3 Then c.Add 9
    Next: P s: s = ""
    Set c = Numbered(1, 2, 3): For Each v In c: s = s & v: If v = 3 Then c.Remove "k3"
    Next: P s: s = ""
    Set c = Numbered(1, 2, 3): For Each v In c: s = s & v: If v = 3 Then c.Remove "k3": c.Add 9
    Next: P s: s = ""
    Set c = Numbered(1, 2, 3): For Each v In c: s = s & v: If v = 2 Then c.Remove "k2": c.Add 9
    Next: P s: s = ""
    Set c = Numbered(1, 2, 3): For Each v In c: s = s & v: If v = 2 Then c.Remove "k3": c.Add 9
    Next: P s: s = ""
    Set c = Numbered(1, 2, 3): For Each v In c: s = s & v: If v = 1 Then c.Remove "k2": c.Add 2, "k2", "k3"
    Next: P s: s = ""
    Set c = Numbered(1, 2, 3): For Each v In c: s = s & v: n = n + 1: If n < 3 Then c.Remove 1: c.Remove 1: c.Remove 1: c.Add 7: c.Add 8: c.Add 9
    Next: P s: s = "": n = 0
    Set c = Numbered(1, 2, 3): For Each v In c: For Each w In c: s = s & v & w & " ": If v = 1 And w = 1 Then c.Remove "k2"
    Next: Next: P s: s = ""
    Set c = Numbered(1, 2, 3): For Each v In c: For Each w In c: s = s & v & w & " ": If v = 1 And w = 1 Then c.Remove "k3"
    Next: Next: P s: s = ""
    Set c = Numbered(1, 2, 3, 4): For Each v In c: For Each w In c: s = s & v & w & " ": If v = 2 And w = 3 Then c.Remove "k3"
    Next: Next: P s: s = ""
    For Each v In Numbered(1, 2, 3): s = s & v: Next: P s: s = ""
    Set c = New Collection: For i = 1 To 5: c.Add i: Next: For Each v In c: s = s & v: c.Add v * 10: If c.Count > 12 Then Exit For
    Next: P s: s = ""
    Coll_Walk = Done()
End Function
Public Function Coll_Late() As String
    Dim c As Object, v As Variant, r As Variant
    On Error Resume Next
    Set c = New Collection: c.Add 5: c.Add Array(1, 2): c.Add New Collection, "c"
    v = c: P TypeName(v)
    r = Empty: r = c("c"): P r
    r = Empty: r = c("c")(1): P r
    r = Empty: r = c(1)(1): P r
    r = Empty: r = c(2)(1): P r
    r = Empty: r = c(2)(5): P r
    c(2)(0) = 9: P 0: P c(2)(0)
    Set r = c(1): P 0
    Set r = c(2): P 0
    Set r = c("c"): P TypeName(r)
    r = Empty: r = c + 1: P r
    r = Empty: r = c & "": P r
    r = Empty: r = c("c") & "": P r
    r = Empty: r = (c = 1): P r
    r = Empty: r = IsObject(c("c")): P r
    r = Empty: r = Len(c("c")): P r
    r = Empty: r = c.Count(1): P r
    r = Empty: r = c.Nope: P r
    r = Empty: r = c.Item: P r
    r = Empty: r = c.Item(1, 2): P r
    r = Empty: r = c(1, 2): P r
    r = Empty: r = c(): P r
    r = Empty: r = c.Add(5): P r
    r = Empty: r = c.Remove(1): P r: P c.Count
    Coll_Late = Done()
End Function
Public Function Coll_Early() As String
    Dim c As New Collection, v As Variant, r As Variant, d As Collection
    On Error Resume Next
    c.Add 5: c.Add Array(1, 2): c.Add New Collection, "c"
    v = Empty: v = c("c"): P v
    r = Empty: r = c("c")(1): P r
    r = Empty: r = c(1)(1): P r
    r = Empty: r = c(2)(1): P r
    r = Empty: r = c(2)(5): P r
    c(2)(0) = 9: P 0: P c(2)(0)
    Set r = c(1): P 0
    Set r = c(2): P 0
    Set d = c(1): P 0
    Set d = c(2): P 0
    Set r = c("c"): P TypeName(r)
    r = Empty: r = c("c") & "": P r
    r = Empty: r = (c(1) = 5): P r
    r = Empty: r = IsObject(c("c")): P r
    r = Empty: r = Len(c("c")): P r
    r = Empty: r = Len(c(1)): P r
    c("c") = 5: P 0
    c(2) = 5: P 0
    Set c(2) = c: P 0
    Set c("c") = c: P 0
    c.Item(1) = 5: P 0
    Coll_Early = Done()
End Function

' ---- Scripting.Dictionary
Public Function Dict_Basics() As String
    Dim d As Object, r As Variant, v As Variant, k As Variant
    On Error Resume Next
    Set d = CreateObject("Scripting.Dictionary"): P TypeName(d): P d.Count: P d.CompareMode: P d.Exists("a"): P d.Item("a"): P d.Count: P d.Exists("a")
    d.RemoveAll: P d.Count: d.Add "a", 1: d.Add "b", "two": d.Add "a", 3: P 0: P d.Count: P d("a"): P d("A"): P d.Count: P Join(d.Keys, "|"): P d.Items()(1): P UBound(d.Items): P LBound(d.Keys)
    d("a") = 5: P d("a"): d.Item("c") = 6: P d.Item("c"): d!x = 7: P d!x: P d("x"): d.Remove "a": P d.Count: d.Remove "a": P 0: P Join(d.Keys, "|")
    d.Key("b") = "bb": P Join(d.Keys, "|"): d.Key("nope") = "z": P 0: d.Key("bb") = "c": P 0: P Join(d.Keys, "|"): d.Key("bb") = "bb": P 0
    r = Empty: r = d.Keys(0): P r: r = Empty: r = d.Items(0): P r: r = Empty: r = d.Keys()(0): P r
    For Each v In d: P v: Next
    For Each v In d.Items: P v: Next
    d.CompareMode = 1: P 0: d.RemoveAll: d.CompareMode = 1: P d.CompareMode: d.Add "a", 1: P d.Exists("A"): d.Add "A", 2: P 0: P d("A"): P Join(d.Keys, "|"): d.CompareMode = 1: P 0
    d.RemoveAll: d.CompareMode = 2: P d.CompareMode: d.CompareMode = 5: P d.CompareMode: d.CompareMode = -1: P d.CompareMode: d.CompareMode = 1031: P d.CompareMode
    P d.Nope: d.Count = 5: P 0: P VarType(d.Keys): P UBound(CreateObject("Scripting.Dictionary").Keys): P TypeName(d.Items)
    P IsObject(d.Item("obj")): Set d("obj") = d: P TypeName(d("obj")): P IsObject(d("obj")): d("arr") = Array(1, 2): P d("arr")(1): Set d.Item("n") = Nothing: P d("n") Is Nothing
    Dict_Basics = Done()
End Function
Public Function Dict_Keys() As String
    Dim d As Object, v As Variant, k As Variant, i As Long
    On Error Resume Next
    Set d = CreateObject("Scripting.Dictionary")
    For Each k In Array(1, CLng(1), CDbl(1), CSng(1), CByte(1), CCur(1), CDec(1), True, CDate(1), "1", CLngLng(1), 1.5, CSng(1.5), CDec(1.5), CCur(1.5), "1,5", Empty, 0, "", Null, False, -1, "0", "a", "A", "ä", "Ä", CVErr(2007), CVErr(2008), #1/2/2000#, 36527, 0.1, CSng(0.1), CDec(0.1), 1E+300, 9007199254740993^, 9007199254740992#, "a ", ChrW(0), 2147483648#, -0.0)
        i = i + 1: d.Add k, i: If Err.Number <> 0 Then P 0 Else P d.Count
    Next
    For Each k In d.Keys: P k: Next
    d.Add Array(1), 5: P 0: P d.Exists(Array(1)): d.Remove Array(1): P 0: P d(Array(1)): P d.Count
    d.Add d, "self": P d(d): P d.Exists(d): P d.Exists(Nothing): d.Add Nothing, "none": P d(Nothing)
    Set v = New Collection: v.Add 1: d.Add v, "coll": P d(v): P d.Exists(New Collection)
    P d(1): P d(1#): P d("1"): P d(True): P d(-1): P d(0): P d(Empty): P d(""): P d(Null): P d.Count
    Dict_Keys = Done()
End Function
Public Function Dict_Each() As String
    Dim d As Object, v As Variant, s As String, n As Long
    On Error Resume Next
    Set d = CreateObject("Scripting.Dictionary"): For n = 1 To 5: d.Add "k" & n, n: Next
    For Each v In d: s = s & v & " ": If v = "k2" Then d.Remove "k3"
    Next: P s: s = ""
    For Each v In d: s = s & v & " ": If v = "k2" Then d.Remove "k2"
    Next: P s: s = "": n = 0
    For Each v In d: s = s & v & " ": n = n + 1: If n < 3 Then d.Add "n" & n, n
    Next: P s: s = ""
    d.Remove "k1": d.Add "k1", 1: d.Remove "n1": d.Add "z", 1: P Join(d.Keys, " ")
    For Each v In d: s = s & v & " ": d.RemoveAll: Next: P s: P d.Count
    Dict_Each = Done()
End Function

' ---- VBScript.RegExp
Private Function Found(ByVal pattern As String, ByVal s As String, Optional ByVal flags As String) As String
    Dim r As Object, m As Object, x As Variant, i As Long
    On Error Resume Next
    Set r = CreateObject("VBScript.RegExp")
    r.pattern = pattern: r.Global = InStr(flags, "g") > 0: r.IgnoreCase = InStr(flags, "i") > 0: r.MultiLine = InStr(flags, "m") > 0
    For Each m In r.Execute(s)
        Found = Found & m.FirstIndex & "+" & m.Length & "<" & m.Value & ">"
        For i = 0 To m.SubMatches.Count - 1: x = m.SubMatches(i): Found = Found & "(" & TypeName(x) & " " & x & ")": Next
    Next
    If Err.Number <> 0 Then Found = Found & "E" & Err.Number & ":" & Err.Description
    Err.Clear
End Function
Private Function Changed(ByVal pattern As String, ByVal s As String, ByVal by As String, Optional ByVal flags As String = "g") As String
    Dim r As Object
    On Error Resume Next
    Set r = CreateObject("VBScript.RegExp")
    r.pattern = pattern: r.Global = InStr(flags, "g") > 0: r.IgnoreCase = InStr(flags, "i") > 0: r.MultiLine = InStr(flags, "m") > 0
    Changed = r.Replace(s, by)
    If Err.Number <> 0 Then Changed = Changed & "E" & Err.Number & ":" & Err.Description
    Err.Clear
End Function

Public Function Reg_Found1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("a", "banana", "g"): P r
    r = Empty: r = Found("a", "banana", ""): P r
    r = Empty: r = Found("an", "banana", "g"): P r
    r = Empty: r = Found("A", "banana", "gi"): P r
    r = Empty: r = Found("x", "banana", "g"): P r
    r = Empty: r = Found("", "abc", "g"): P r
    r = Empty: r = Found("", "", "g"): P r
    r = Empty: r = Found("(?:)", "ab", "g"): P r
    r = Empty: r = Found(".", "a" & ChrW(10) & "b" & ChrW(13) & "c", "g"): P r
    r = Empty: r = Found("^b", "a" & ChrW(10) & "b", "gm"): P r
    r = Empty: r = Found("^b", "a" & ChrW(10) & "b", "g"): P r
    r = Empty: r = Found("a$", "a" & ChrW(10) & "b", "gm"): P r
    r = Empty: r = Found("a$", "a" & ChrW(10) & "b", "g"): P r
    r = Empty: r = Found("a$", "a" & ChrW(10), "g"): P r
    r = Empty: r = Found("^", "a" & ChrW(10) & "b" & ChrW(13) & ChrW(10) & "c" & ChrW(13) & "d", "gm"): P r
    r = Empty: r = Found("$", "a" & ChrW(10) & "b" & ChrW(13) & ChrW(10) & "c" & ChrW(13) & "d", "gm"): P r
    r = Empty: r = Found("$", "a" & ChrW(10), "g"): P r
    r = Empty: r = Found("\d+", "a12b345", "g"): P r
    r = Empty: r = Found("\D+", "a12b345", "g"): P r
    r = Empty: r = Found("\w+", "a_1 äb ß", "g"): P r
    r = Empty: r = Found("\W", "a_ä1", "g"): P r
    r = Empty: r = Found("\s", "a b" & ChrW(9) & "c d" & ChrW(10) & "e" & ChrW(8195) & "f" & ChrW(12288) & "g" & ChrW(65279) & "h" & ChrW(8232) & "i" & ChrW(11) & "j" & ChrW(12) & "k", "g"): P r
    r = Empty: r = Found("\S+", "a b c", "g"): P r
    r = Empty: r = Found("\bfoo\b", "foo food foo", "g"): P r
    r = Empty: r = Found("\Boo", "foo oo", "g"): P r
    r = Empty: r = Found("\b", "ab cd", "g"): P r
    r = Empty: r = Found("(a)(b)?", "ab a", "g"): P r
    r = Empty: r = Found("(a)|(b)", "ab", "g"): P r
    r = Empty: r = Found("((a)b)*", "ababa", "g"): P r
    r = Empty: r = Found("(a*)*", "aab", "g"): P r
    r = Empty: r = Found("(a*)+", "aab", "g"): P r
    r = Empty: r = Found("(?:a|(b))*", "ab", "g"): P r
    r = Empty: r = Found("(?:(a)|b)*", "ab", "g"): P r
    r = Empty: r = Found("(z)((a+)?(b+)?(c))*", "zaacbbbcac", "g"): P r
    r = Empty: r = Found("a{2}", "aaaaa", "g"): P r
    r = Empty: r = Found("a{2,}", "aaaaa", "g"): P r
    r = Empty: r = Found("a{1,3}", "aaaaa", "g"): P r
    r = Empty: r = Found("a{1,3}?", "aaaaa", "g"): P r
    r = Empty: r = Found("a{0}", "aa", "g"): P r
    r = Empty: r = Found("a{,3}", "a{,3}", "g"): P r
    r = Empty: r = Found("a{", "a{", "g"): P r
    r = Empty: r = Found("a{x}", "a{x}", "g"): P r
    r = Empty: r = Found("a{2", "a{2", "g"): P r
    r = Empty: r = Found("a{3,2}", "aaa", "g"): P r
    r = Empty: r = Found("{", "{", "g"): P r
    Reg_Found1 = Done()
End Function

Public Function Reg_Found2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("}", "}", "g"): P r
    r = Empty: r = Found("]", "]", "g"): P r
    r = Empty: r = Found("a{1}{2}", "aaa", "g"): P r
    r = Empty: r = Found("a*?b", "aab", "g"): P r
    r = Empty: r = Found("a+?", "aaa", "g"): P r
    r = Empty: r = Found("a??", "aa", "g"): P r
    r = Empty: r = Found("a**", "a", "g"): P r
    r = Empty: r = Found("a+*", "a", "g"): P r
    r = Empty: r = Found("*a", "a", "g"): P r
    r = Empty: r = Found("+", "a", "g"): P r
    r = Empty: r = Found("?", "a", "g"): P r
    r = Empty: r = Found("a|*", "a", "g"): P r
    r = Empty: r = Found("(*a)", "a", "g"): P r
    r = Empty: r = Found("^*", "a", "g"): P r
    r = Empty: r = Found("$*", "a", "g"): P r
    r = Empty: r = Found("\b+", "a", "g"): P r
    r = Empty: r = Found("(?=a)*", "a", "g"): P r
    r = Empty: r = Found("(a", "a", "g"): P r
    r = Empty: r = Found("a)", "a", "g"): P r
    r = Empty: r = Found("()", "a", "g"): P r
    r = Empty: r = Found("[a", "a", "g"): P r
    r = Empty: r = Found("[", "a", "g"): P r
    r = Empty: r = Found("[]", "a", "g"): P r
    r = Empty: r = Found("[]a]", "]a", "g"): P r
    r = Empty: r = Found("[^]", "a", "g"): P r
    r = Empty: r = Found("[^]a]", "b]a", "g"): P r
    r = Empty: r = Found("[b-a]", "a", "g"): P r
    r = Empty: r = Found("[a-]", "a-b", "g"): P r
    r = Empty: r = Found("[-a]", "a-b", "g"): P r
    r = Empty: r = Found("[a-c-e]", "abc-de", "g"): P r
    r = Empty: r = Found("[\d-z]", "1-z", "g"): P r
    r = Empty: r = Found("[a-\d]", "a-1b", "g"): P r
    r = Empty: r = Found("[\w]", "a_ä", "g"): P r
    r = Empty: r = Found("[^\w]", "a_ä", "g"): P r
    r = Empty: r = Found("[\W\w]", "aä", "g"): P r
    r = Empty: r = Found("[\s\S]", "a" & ChrW(10), "g"): P r
    r = Empty: r = Found("[.]", "a.", "g"): P r
    r = Empty: r = Found("[\]]", "]", "g"): P r
    r = Empty: r = Found("[\b]", "a" & ChrW(8), "g"): P r
    r = Empty: r = Found("[\B]", "aB", "g"): P r
    r = Empty: r = Found("[$^]", "$^", "g"): P r
    r = Empty: r = Found("[a-zA-Z0-9_\.]+", "foo.bar x", "g"): P r
    r = Empty: r = Found("[A-Z]", "abC", "gi"): P r
    r = Empty: r = Found("[^a]", "Aab", "gi"): P r
    r = Empty: r = Found("[ä]", "Ä", "gi"): P r
    Reg_Found2 = Done()
End Function

Public Function Reg_Found3() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("ä", "Ä", "gi"): P r
    r = Empty: r = Found("ß", "SS" & ChrW(7838), "gi"): P r
    r = Empty: r = Found("[Z-a]", "z_A", "gi"): P r
    r = Empty: r = Found("k", ChrW(8490), "gi"): P r
    r = Empty: r = Found(ChrW(963), ChrW(962) & ChrW(931), "gi"): P r
    r = Empty: r = Found("i", ChrW(304) & ChrW(305) & "I", "gi"): P r
    r = Empty: r = Found("(a)\1", "aab", "g"): P r
    r = Empty: r = Found("\1(a)", "aa", "g"): P r
    r = Empty: r = Found("(a)\2", "aa" & ChrW(2), "g"): P r
    r = Empty: r = Found("\1", ChrW(1), "g"): P r
    r = Empty: r = Found("(?:(a)|b)\1", "aab", "g"): P r
    r = Empty: r = Found("\8", "8", "g"): P r
    r = Empty: r = Found("\07", ChrW(7), "g"): P r
    r = Empty: r = Found("\0", "a" & ChrW(0), "g"): P r
    r = Empty: r = Found("\101", "A", "g"): P r
    r = Empty: r = Found("\x41", "A", "g"): P r
    r = Empty: r = Found("\x4", "x4", "g"): P r
    r = Empty: r = Found("\u0041", "A", "g"): P r
    r = Empty: r = Found("\u41", "u41", "g"): P r
    r = Empty: r = Found("\cA", ChrW(1), "g"): P r
    r = Empty: r = Found("\c", "c\c", "g"): P r
    r = Empty: r = Found("\c1", "c1\c1", "g"): P r
    r = Empty: r = Found("\e", "e" & ChrW(27), "g"): P r
    r = Empty: r = Found("\a", "a" & ChrW(7), "g"): P r
    r = Empty: r = Found("\t\n\r\f\v", ChrW(9) & ChrW(10) & ChrW(13) & ChrW(12) & ChrW(11), "g"): P r
    r = Empty: r = Found("\q", "q", "g"): P r
    r = Empty: r = Found("\", "\", "g"): P r
    r = Empty: r = Found("a\", "a\", "g"): P r
    r = Empty: r = Found("\/", "/", "g"): P r
    r = Empty: r = Found("\-", "-", "g"): P r
    r = Empty: r = Found("\_", "_", "g"): P r
    r = Empty: r = Found("\k", "k", "g"): P r
    r = Empty: r = Found("\p{L}", "p{L}", "g"): P r
    r = Empty: r = Found("\Z", "Z", "g"): P r
    r = Empty: r = Found("\A", "A", "g"): P r
    r = Empty: r = Found("\z", "z", "g"): P r
    r = Empty: r = Found("(a)(b)(c)(d)(e)(f)(g)(h)(i)(j)\10", "abcdefghijj", "g"): P r
    r = Empty: r = Found("(a)\10", "a" & ChrW(8), "g"): P r
    r = Empty: r = Found("(a)\11", "a" & ChrW(9), "g"): P r
    r = Empty: r = Found("a(?=b)", "abac", "g"): P r
    r = Empty: r = Found("a(?!b)", "abac", "g"): P r
    r = Empty: r = Found("(?=(a+))a*b\1", "baaabac", "g"): P r
    r = Empty: r = Found("(?!(a))b", "b", "g"): P r
    r = Empty: r = Found("(?<=a)b", "ab", "g"): P r
    r = Empty: r = Found("(?<n>a)", "a", "g"): P r
    Reg_Found3 = Done()
End Function

Public Function Reg_Found4() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("(?i)a", "A", "g"): P r
    r = Empty: r = Found("(?>a)", "a", "g"): P r
    r = Empty: r = Found("(?#c)a", "a", "g"): P r
    r = Empty: r = Found("(?a)", "a", "g"): P r
    r = Empty: r = Found("(?", "a", "g"): P r
    r = Empty: r = Found("(?:", "a", "g"): P r
    r = Empty: r = Found("(?:a", "a", "g"): P r
    r = Empty: r = Found("(?=a", "a", "g"): P r
    r = Empty: r = Found("a|ab", "ab", "g"): P r
    r = Empty: r = Found("(a|ab)(c|bcd)(d*)", "abcd", "g"): P r
    r = Empty: r = Found("|a", "a", "g"): P r
    r = Empty: r = Found("a|", "ba", "g"): P r
    r = Empty: r = Found("a||b", "cb", "g"): P r
    r = Empty: r = Found("^(\w+)\s(\w+)$", "foo bar", "g"): P r
    r = Empty: r = Found("([A-Z]+)-(\d{3})", "AB-123 CD-4567", "g"): P r
    r = Empty: r = Found("^(?:\+|-)?\d+(?:,\d+)?$", "-12,5", ""): P r
    r = Empty: r = Found("(\d+)[^\d]+(\d+)", "12abc34 5x6", "g"): P r
    r = Empty: r = Found("<(\w+)>.*?</\1>", "<a>x</a><b>y</b>", "g"): P r
    r = Empty: r = Found("""([^""]*)""", "x ""a"" """" y", "g"): P r
    r = Empty: r = Found("(\w)(\d)?", "a1b", "g"): P r
    r = Empty: r = Found("a.c", "a" & ChrW(55357) & "c a" & ChrW(55357) & ChrW(56832) & "c", "g"): P r
    r = Empty: r = Found("x*", "axxb", "g"): P r
    r = Empty: r = Found("(?:x|)", "ax", "g"): P r
    r = Empty: r = Found("\d{1,2}\.\d{1,2}\.\d{4}", "am 1.2.2003 und 11.12.2013", "g"): P r
    r = Empty: r = Found("a{99999}", "a", "g"): P r
    r = Empty: r = Found("a{0,99999}", "aa", "g"): P r
    r = Empty: r = Found("a{4294967296}", "a", "g"): P r
    r = Empty: r = Found("(((((((((((a)))))))))))\11", "aa", "g"): P r
    r = Empty: r = Found("[\x41-\x43]", "ABCD", "g"): P r
    r = Empty: r = Found("[\101]", "A", "g"): P r
    r = Empty: r = Found("[\u0041-C]", "ABCD", "g"): P r
    r = Empty: r = Found("[\cA]", ChrW(1) & "c", "g"): P r
    r = Empty: r = Found("[\c]", "c\", "g"): P r
    r = Empty: r = Found("[\-a]", "-a", "g"): P r
    r = Empty: r = Found("[a\-c]", "abc-", "g"): P r
    r = Empty: r = Found("[--/]", "-./", "g"): P r
    r = Empty: r = Found("[\1]", ChrW(1), "g"): P r
    r = Empty: r = Found("[\8]", "8", "g"): P r
    Reg_Found4 = Done()
End Function

Public Function Reg_Changed() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Changed("a", "banana", "x"): P r
    r = Empty: r = Changed("a", "banana", ""): P r
    r = Empty: r = Changed("(a)(n)", "banana", "$2$1"): P r
    r = Empty: r = Changed("a", "banana", "$"): P r
    r = Empty: r = Changed("a", "banana", "$$"): P r
    r = Empty: r = Changed("a", "banana", "$&$&"): P r
    r = Empty: r = Changed("a", "banana", "[$`]"): P r
    r = Empty: r = Changed("a", "banana", "[$']"): P r
    r = Empty: r = Changed("(a)", "banana", "$1$2"): P r
    r = Empty: r = Changed("(a)", "banana", "$0"): P r
    r = Empty: r = Changed("(a)", "banana", "$10"): P r
    r = Empty: r = Changed("(a)", "banana", "$01"): P r
    r = Empty: r = Changed("(a)", "banana", "$001"): P r
    r = Empty: r = Changed("a", "banana", "$1"): P r
    r = Empty: r = Changed("a", "banana", "\1"): P r
    r = Empty: r = Changed("a", "banana", "\n"): P r
    r = Empty: r = Changed("(a)|(n)", "banana", "<$1$2>"): P r
    r = Empty: r = Changed("", "abc", "-"): P r
    r = Empty: r = Changed("x*", "abc", "-"): P r
    r = Empty: r = Changed("$", "abc", "-"): P r
    r = Empty: r = Changed("^", "abc", "-"): P r
    r = Empty: r = Changed("b", "abc", "$+"): P r
    r = Empty: r = Changed("(b)", "abc", "$_"): P r
    r = Empty: r = Changed("b", "abc", "$x"): P r
    r = Empty: r = Changed("(a)(b)(c)(d)(e)(f)(g)(h)(i)(j)(k)", "abcdefghijk", "$11-$10-$1"): P r
    r = Empty: r = Changed("\s+", " a  b ", " "): P r
    r = Empty: r = Changed("^\s+|\s+$", "  a b  ", ""): P r
    r = Empty: r = Changed("(\d+)\.(\d+)", "3.14 2.7", "$2,$1"): P r
    r = Empty: r = Changed("(b)?", "abc", "[$1]"): P r
    r = Empty: r = Changed("a", "", "x"): P r
    r = Empty: r = Changed("", "", "x"): P r
    r = Empty: r = Changed("a", "banana", "x", ""): P r
    r = Empty: r = Changed("A", "banana", "x", "i"): P r
    Reg_Changed = Done()
End Function
Public Function Reg_Objects() As String
    Dim r As Object, m As Object, c As Object, v As Variant
    On Error Resume Next
    Set r = CreateObject("VBScript.RegExp"): P TypeName(r): P r.pattern: P r.Global: P r.IgnoreCase: P r.MultiLine
    P r.Test("abc"): r.pattern = "b(c)": P r.Test("abc"): P r.Test("x"): P r.pattern: P r
    Set c = r.Execute("abcbc"): P TypeName(c): P c.Count: Set m = c(0): P TypeName(m): P m: P m.Value: P m.FirstIndex: P m.Length: P TypeName(m.SubMatches): P m.SubMatches.Count: P m.SubMatches(0): P m.SubMatches(1): P c(1): P c.Item(0): P c("0"): P c(-1): P Len(m)
    r.Global = True: Set c = r.Execute("abcbc"): P c.Count: P c(1).FirstIndex: P r.Execute("zzz").Count: P r.Execute(5).Count: P r.Test(Null): P r.Test(Empty): P r.Execute("zzz")(0)
    For Each v In c(0).SubMatches: P v: Next
    r.pattern = "(": P 0: P r.Test("a"): P r.pattern: r.pattern = Null: P 0: r.pattern = 5: P r.Test("5")
    r.Nope = 5: P 0: P r.Execute(): P r.Replace("5a5", 7): P c.Nope
    Reg_Objects = Done()
End Function

' ---- ADODB.Stream, in memory
Private Function Hexed(v As Variant) As String
    Dim i As Long
    If IsNull(v) Then Hexed = "Null": Exit Function
    For i = LBound(v) To UBound(v): Hexed = Hexed & Right$("0" & Hex$(v(i)), 2): Next
End Function
Private Function Encoded(ByVal s As String, ByVal charset As String) As String
    Dim t As Object
    On Error Resume Next
    Set t = CreateObject("ADODB.Stream"): t.Open: t.Type = 2: t.charset = charset: t.WriteText s: t.Position = 0: t.Type = 1: Encoded = Hexed(t.Read)
    If Err.Number <> 0 Then Encoded = Encoded & "E" & Err.Number
    Err.Clear
End Function
Private Function Decoded(bytes As Variant, ByVal charset As String) As String
    Dim t As Object, b() As Byte, i As Long
    On Error Resume Next
    ReDim b(UBound(bytes)): For i = 0 To UBound(bytes): b(i) = bytes(i): Next
    Set t = CreateObject("ADODB.Stream"): t.Open: t.Type = 1: t.Write b: t.Position = 0: t.Type = 2: t.charset = charset: Decoded = t.ReadText
    If Err.Number <> 0 Then Decoded = Decoded & "E" & Err.Number
    Err.Clear
End Function
Public Function Stream_Text() As String
    Dim c As Variant
    For Each c In Array("utf-8", "UTF-8", "unicode", "utf-16", "utf-16be", "unicodeFFFE", "us-ascii", "ascii", "iso-8859-1", "windows-1252", "windows-1250", "windows-1251", "iso-8859-15", "iso-8859-2", "ibm850", "ibm437", "utf-7", "utf-32", "shift_jis", "gb2312", "big5", "euc-kr", "koi8-r", "x-ansi", "_autodetect", "nope", "")
        P c: P Encoded("aä" & ChrW(8364) & ChrW(1046) & ChrW(12354), c): P Encoded("", c): P Decoded(Array(97, 228, 128, 160), c)
    Next
    P Decoded(Array(239, 187, 191, 97, 195, 164), "utf-8"): P Decoded(Array(97, 195, 164), "utf-8"): P Decoded(Array(255, 254, 97, 0), "unicode"): P Decoded(Array(97, 0, 98, 0), "unicode"): P Decoded(Array(254, 255, 0, 97), "unicode"): P Decoded(Array(97, 0, 98), "unicode"): P Decoded(Array(240, 159, 152, 128), "utf-8"): P Encoded(ChrW(&HD83D) & ChrW(&HDE00), "utf-8"): P Encoded(ChrW(&HD83D), "utf-8")
    Stream_Text = Done()
End Function
Public Function Stream_Places() As String
    Dim t As Object, c As Variant
    On Error Resume Next
    For Each c In Array("utf-8", "unicode", "utf-16be", "iso-8859-1", "shift_jis", "gb2312")
        Set t = CreateObject("ADODB.Stream"): t.Open: t.charset = c: t.WriteText "aä" & ChrW(1046) & "b" & vbCrLf & "zwei" & vbLf & "drei" & vbCr & "vier" & vbCrLf: P c & t.Size & "/" & t.Position
        t.Position = 0: P t.ReadText(1) & t.Position: P t.ReadText(1) & t.Position: P t.ReadText(1) & t.Position: P t.ReadText(2) & t.Position: P t.ReadText(-2) & t.Position: P t.ReadText(-2) & t.Position & t.EOS: P t.ReadText(-2) & t.Position
        t.Position = 0: t.LineSeparator = 10: P t.ReadText(-2) & "|" & t.Position: P t.ReadText(-2) & "|" & t.Position: t.LineSeparator = 13: P t.ReadText(-2) & "|" & t.Position: P t.ReadText(-2) & "|" & t.Position: t.LineSeparator = -1
        t.Position = 1: P t.ReadText(2) & t.Position: t.Position = 2: P t.ReadText(1) & t.Position: t.Position = 3: P t.ReadText(1) & t.Position
        t.Position = t.Size: t.WriteText "x": P t.Size: t.Position = 4: t.WriteText "yz": P t.Size & "/" & t.Position: t.Position = 0: P t.ReadText: t.SkipLine: P 0: P t.ReadText(0): P t.ReadText(-3): P 0
    Next
    Stream_Places = Done()
End Function
Public Function Stream_Damaged() As String
    P Decoded(Array(97, 164, 98), "utf-8"): P Decoded(Array(97, 195, 98), "utf-8"): P Decoded(Array(97, 195), "utf-8"): P Decoded(Array(97, 226, 130), "utf-8"): P Decoded(Array(97, 226, 130, 98), "utf-8"): P Decoded(Array(240, 159, 152, 98), "utf-8"): P Decoded(Array(97, 255, 98), "utf-8"): P Decoded(Array(97, 192, 128, 98), "utf-8"): P Decoded(Array(237, 160, 128, 98), "utf-8"): P Decoded(Array(97, 0, 98), "utf-8"): P Decoded(Array(195, 164, 0), "utf-8"): P Decoded(Array(164, 164, 164, 97), "utf-8"): P Decoded(Array(97, 239, 187, 191, 98), "utf-8"): P Decoded(Array(239, 187, 191, 239, 187, 191, 98), "utf-8")
    P Decoded(Array(97, 228, 98), "shift_jis"): P Decoded(Array(97, 228), "shift_jis"): P Decoded(Array(97, 255, 98), "shift_jis"): P Decoded(Array(130, 160, 130), "shift_jis"): P Decoded(Array(177, 178), "shift_jis"): P Decoded(Array(97, 228, 98), "gb2312"): P Decoded(Array(97, 228), "gb2312"): P Decoded(Array(97, 228, 98), "euc-kr"): P Decoded(Array(97, 228, 98), "big5"): P Decoded(Array(97, 200, 98), "us-ascii")
    P Decoded(Array(43, 65, 79, 81, 45, 97), "utf-7"): P Decoded(Array(43, 45, 97), "utf-7"): P Decoded(Array(97, 43), "utf-7"): P Decoded(Array(43, 65, 79, 81, 97), "utf-7"): P Decoded(Array(0, 97, 0), "utf-16be"): P Decoded(Array(254, 255, 0, 97), "utf-16be"): P Decoded(Array(255, 254, 97, 0), "utf-16be"): P Decoded(Array(0, 216, 97, 0), "unicode"): P Decoded(Array(255, 254, 255, 254, 97, 0), "unicode"): P Decoded(Array(255, 254), "unicode"): P Decoded(Array(255), "unicode"): P Decoded(Array(97, 0, 0, 0, 98, 0), "unicode")
    Stream_Damaged = Done()
End Function
Public Function Stream_Names() As String
    Dim c As Variant
    For Each c In Array("utf-16le", "UTF-16LE", "unicodefffe", "UnicodeFFFE", "utf8", "utf-8 ", " utf-8", "latin1", "l1", "iso_8859-1", "iso8859-1", "cp1252", "1252", "windows-1252", "ansi", "iso-8859-3", "iso-8859-5", "iso-8859-7", "iso-8859-8", "iso-8859-9", "iso-8859-13", "windows-1253", "windows-1254", "windows-1255", "windows-1256", "windows-1257", "windows-1258", "windows-874", "macintosh", "x-mac-roman", "koi8-u", "iso-2022-jp", "iso-2022-kr", "hz-gb-2312", "gb18030", "gbk", "euc-jp", "sjis", "ks_c_5601-1987", "johab", "ibm852", "ibm866", "cp866", "dos-862", "utf-32be", "ucs-2", "iso-10646-ucs-2", "us", "x-user-defined", "_autodetect_all", "_autodetect_kr")
        P c & "=" & Encoded("aä" & ChrW(8364) & ChrW(1046) & ChrW(12354), c)
    Next
    Stream_Names = Done()
End Function
Public Function Stream_More() As String
    Dim t As Object, u As Object, b(1 To 3) As Byte, n(1) As Integer, v As Variant
    On Error Resume Next
    Set t = CreateObject("ADODB.Stream"): t.Close: P 0: t.Mode = 3: P t.Mode: t.Open: P t.Mode: t.Open: P 0: t.Mode = 1: P 0: P t.Mode: t.Cancel: P 0: t.Type = 5: P 0: t.Type = 0: P 0: P t.Type: t.WriteText 5: P t.Size: t.WriteText Null: P 0: t.WriteText Empty: P t.Size: t.WriteText "a", 2: P 0: t.WriteText "a", True: P 0: t.Position = 0: P t.ReadText: t.Close: P 0: t.WriteText "a": P 0: P t.EOS: P 0: t.SetEOS: P 0: t.Flush: P 0
    b(1) = 1: b(2) = 2: b(3) = 3: Set t = CreateObject("ADODB.Stream"): t.Type = 1: t.Open: t.Write b: P t.Size: t.Write n: P 0: t.Write Array(1, 2): P 0: v = b: t.Write v: P t.Size: t.Write "": P 0: t.Write Empty: P 0: t.WriteText "a": P 0: t.Position = 0: P t.ReadText: P 0: v = t.Read(0): P TypeName(v): v = t.Read(2): P TypeName(v) & LBound(v) & UBound(v): P t.Position: v = t.Read(100): P UBound(v): v = t.Read(-2): P 0: v = t.Read(-1): P TypeName(v): t.SkipLine: P 0
    t.Position = 1: t.charset = "utf-8": P 0: P t.charset: t.Position = 0: t.charset = "utf-8": P 0: P t.charset: t.Type = 2: P 0: P t.ReadText(1): t.Type = 2: P 0: t.Type = 1: P 0: t.Position = 0: t.charset = "nope": P 0: P t.charset: t.LineSeparator = 13: P t.LineSeparator: t.LineSeparator = -1
    Set t = CreateObject("ADODB.Stream"): t.Open: t.charset = "utf-8": t.WriteText "aäb": Set u = CreateObject("ADODB.Stream"): u.Open: u.charset = "iso-8859-1": t.Position = 0: t.CopyTo u: P u.Size: P t.Position: u.Position = 0: P u.ReadText: t.Position = 0: t.CopyTo u, 2: P u.Size: P t.Position: u.Position = 0: P u.ReadText: t.Position = 3: t.CopyTo u: P u.Size: t.CopyTo u, -2: P 0: t.CopyTo u, 0: P 0: t.CopyTo t: P 0: t.CopyTo Nothing: P 0
    Set u = CreateObject("ADODB.Stream"): u.Open: u.Type = 1: t.Position = 0: t.CopyTo u: P u.Size: u.Position = 0: P Hexed(u.Read): t.Position = 0: u.Position = 0: u.SetEOS: t.CopyTo u, 2: P u.Size: Set u = CreateObject("ADODB.Stream"): u.Open: t.Position = 0: t.Type = 1: t.CopyTo u: P u.Size: u.Position = 0: P u.ReadText: t.CopyTo u: P u.Size
    Set t = CreateObject("ADODB.Stream"): t.Open: P t.ReadText: P 0: P t.EOS: t.WriteText "": P t.Size: t.WriteText "a": P t.Size: t.Position = 0: t.SetEOS: P t.Size: t.WriteText "b": P t.Size: t.Position = 2: t.WriteText "c": P t.Size: t.Position = 0: P t.ReadText: t.Position = 0: t.charset = "utf-8": t.WriteText "ä": P t.Size: t.Position = 0: P t.ReadText: Dim i As Long: t.Position = 0: t.SetEOS: For i = 1 To 3000: t.WriteText "zeile" & i, 1: Next: P t.Size: t.Position = 0: For i = 1 To 2999: t.SkipLine: Next: P t.ReadText(-2): P t.EOS
    Stream_More = Done()
End Function
Public Function Stream_All() As String
    Dim t As Object, u As Object, v As Variant, b() As Byte
    On Error Resume Next
    Set t = CreateObject("ADODB.Stream"): P TypeName(t): P t.State: P t.Type: P t.charset: P t.LineSeparator: P t.Mode: P t.Size: P t.Position: P t.EOS: t.WriteText "x": P 0: P t.ReadText: t.Close: P 0
    t.Open: P t.State: P t.Size: P t.Position: P t.EOS: t.WriteText "abc": P t.Size: P t.Position: P t.EOS: t.Position = 0: P t.ReadText: P t.ReadText: P t.EOS: t.Position = 2: P t.ReadText(1): P t.ReadText(5): t.Position = 1: P 0: P t.ReadText: t.Position = 99: P 0: t.Position = -1: P 0
    t.WriteText "line", 1: t.WriteText "two", 1: t.WriteText "end": t.Position = 0: P t.ReadText(-2): P t.ReadText(-2): P t.ReadText(-2): P t.ReadText(-2): P t.EOS
    t.Position = 0: t.SkipLine: P t.ReadText(-2): t.LineSeparator = 10: P t.LineSeparator: t.LineSeparator = 5: P 0: t.Position = 0: P t.ReadText(-2): t.Position = 0: t.Type = 1: P 0: P t.ReadText: v = t.Read(4): P Hexed(v): t.Type = 2: P 0: t.charset = "utf-8": P 0
    t.Close: P t.State: t.Open: P t.Size: P t.Type: t.Position = 0: t.SetEOS: P t.Size: t.Type = 1: P t.Type: P Hexed(t.Read): ReDim b(3): b(1) = 5: t.Write b: P t.Size: t.Write "abc": P 0: t.Position = 1: P Hexed(t.Read(2)): P Hexed(t.Read): P Hexed(t.Read): t.Position = 2: t.SetEOS: P t.Size: P TypeName(t.Read): t.Position = 0: P TypeName(t.Read): t.Position = 0: t.Write Null: P 0
    Set u = CreateObject("ADODB.Stream"): u.Open: u.Type = 1: t.Position = 0: t.CopyTo u: P u.Size: t.Position = 0: t.CopyTo u, 1: P u.Size: P u.Position: u.Close: t.CopyTo u: P 0
    Set u = CreateObject("ADODB.Stream"): u.charset = "utf-8": u.Open: u.WriteText "ä": P u.Size: u.Position = 0: P u.ReadText: u.Position = 0: P u.ReadText(1): u.Position = 0: u.WriteText "b": P u.Size: u.Position = 0: P u.ReadText: P u.charset: u.Flush: P 0: P u.Nope
    Stream_All = Done()
End Function
