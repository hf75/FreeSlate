' Files: the statements of the language, what they write byte by byte, folders, and the objects of Scripting for files.
' Everything stands in a folder of its own among the temporary files, which each question makes and takes away.
'== Questions
Option Explicit
Private Type Small
    a As Integer
    b As Byte
    c As Long
    d As Boolean
End Type
Private Type Mixed
    s As String
    f As String * 4
    v As Variant
    x(1 To 2) As Integer
    y() As Integer
    e As Small
    t As Date
    u As Currency
End Type

Private place As String

' The folder of these questions, made new; texts shown afterwards name it <T>.
Private Sub Begin()
    Dim fso As Object
    place = Environ$("TEMP") & "\freeslate-vba-questions"
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(place) Then fso.DeleteFolder place, True
    MkDir place
    place = place & "\"
End Sub
Private Function Finish() As String
    Reset
    ChDir Environ$("TEMP")
    CreateObject("Scripting.FileSystemObject").DeleteFolder Left$(place, Len(place) - 1), True
    Finish = Replace(Done(), Left$(place, Len(place) - 1), "<T>", , , vbTextCompare)
End Function
Private Sub Make(ByVal name As String, ByVal text As String)
    Dim n As Integer
    n = FreeFile
    Open place & name For Output As #n: Close #n
    Open place & name For Binary As #n
    Put #n, , text
    Close #n
End Sub
Private Function Text(ByVal name As String) As String
    Dim n As Integer, s As String
    n = FreeFile
    Open place & name For Binary Access Read Shared As #n
    s = Space$(LOF(n)): Get #n, , s
    Close #n
    Text = s
End Function
Private Function Hexed(ByVal name As String) As String
    Dim n As Integer, b() As Byte, i As Long
    n = FreeFile
    Open place & name For Binary Access Read Shared As #n
    If LOF(n) > 0 Then
        ReDim b(1 To LOF(n)): Get #n, , b
        For i = 1 To UBound(b): Hexed = Hexed & Right$("0" & Hex$(b(i)), 2) & IIf(i Mod 4 = 0, " ", ""): Next
    End If
    Close #n
End Function

' ---- Print and Write
Public Function Print_All() As String
    Dim v As Variant, i As Long
    On Error Resume Next
    Begin
    Open place & "a" For Output As #1
    Print #1, 1; 2; -3
    Print #1, 1, 2, -3
    Print #1, "a"; "b"
    Print #1, "a", "b"
    Print #1, "a"; 1; "b"; -1.5; "c"
    Print #1, "12345678901234", "x"
    Print #1, "1234567890123", "x"
    Print #1, "123456789012345678901234567890", "x"
    Print #1, , "x"
    Print #1, , , "x"
    Print #1, "a", , "b"
    Print #1, ; "x"
    Print #1, "x";
    Print #1, "y";
    Print #1,
    Print #1, "x",
    Print #1, "y"
    Print #1, Tab(5); "x"
    Print #1, "ab"; Tab(5); "x"; Tab(3); "y"
    Print #1, "abcdef"; Tab(3); "y"
    Print #1, Tab; "x"; Tab; "y"
    Print #1, Spc(3); "x"; Spc(0); "y"; Spc(2)
    Print #1, Tab(0); "x"; Tab(-1); "y"
    Print #1, Tab(1); "x"; Tab(1); "y"
    Print #1, True; False; Null; Empty; "|"
    Print #1, #1/2/2000#; #3:04:05 AM#; #1/2/2000 3:04:05 AM#; "|"
    Print #1, CVErr(2007); "|"
    Print #1, 1.5; 1E+20; CCur(1.25); CDec(1.5); CSng(0.1); CByte(7); 1^; "|"
    Print #1, "a" "b"
    Print #1, 1 2
    Print #1, "a" & vbCrLf & "b", "c"
    Print #1, "a" & vbLf & "b", "c"
    Print #1, "a" & vbCr & "b", "c"
    Print #1, "a" & vbTab & "b", "c"
    Print #1, "äö", "x"
    Print #1, ChrW(8364) & ChrW(1046), "x"
    Print #1, Array(1): P 0
    Print #1, Nothing: P 0
    Close #1
    P Text("a")
    Print_All = Finish()
End Function
Public Function Print_Width() As String
    On Error Resume Next
    Begin
    Open place & "a" For Output As #1
    Width #1, 20
    Print #1, "abcdefghijklmnopqrstuvwxyz"
    Print #1, "abcdefghij"; "klmnopqrst"; "uvw"
    Print #1, "abcdefghij"; "klmnopqrstu"; "vw"
    Print #1, "abc", "def", "ghi", "jkl"
    Print #1, 1; 2; 3; 4; 5; 6; 7; 8; 9
    Print #1, "abc"; Tab(25); "x"
    Print #1, "abc"; Tab(15); "x"; Tab(19); "yz"
    Print #1, "abc"; Spc(25); "x"
    Width #1, 0
    Print #1, "abcdefghijklmnopqrstuvwxyz"
    Width #1, 256: P 0: Width #1, -1: P 0: Width #1, 255: P 0: Width #2, 5: P 0
    Close #1
    P Text("a")
    Print_Width = Finish()
End Function
Public Function Write_All() As String
    On Error Resume Next
    Begin
    Open place & "a" For Output As #1
    Write #1, 1, 2, -3
    Write #1, 1; 2; "a"
    Write #1, "a""b", "c,d", "ä"
    Write #1, True, False, Null, Empty
    Write #1, #1/2/2000#, #3:04:05 AM#, #1/2/2000 3:04:05 AM#, #1/2/2000 12:00:00 PM#, #12:00:00 AM#
    Write #1, CVErr(2007), CVErr(5)
    Write #1, 1.5, 1E+20, CCur(1.25), CDec(1.5), CSng(0.1), CByte(7), 1^, 1E-20, -0.5
    Write #1,
    Write #1, "x";
    Write #1, "y",
    Write #1, "z"
    Write #1, , "x"
    Write #1, "x", , "y"
    Write #1, Tab(10); "x"
    Write #1, Spc(3); "x", Spc(2), "y"
    Write #1, "a" & vbCrLf & "b"
    Write #1, Array(1): P 0
    Close #1
    P Text("a")
    Write_All = Finish()
End Function

' ---- Input
Private Sub Read1(v As Variant)
    P v
End Sub
Public Function Input_Variants() As String
    Dim v As Variant, i As Long
    On Error Resume Next
    Begin
    Make "a", "1, 2,-3,1.5,1e3,1d3,&HFF,&O17," & Chr$(34) & "text" & Chr$(34) & ",plain text , " & vbCrLf & _
        "#TRUE#,#FALSE#,#NULL#,#ERROR 2007#,#2000-01-02#,#2000-01-02 03:04:05#,#03:04:05#,#1/2/2000#,#nope#,#,TRUE,Null," & vbCrLf & _
        "1.5.2,1 2,1a,a1,+5,.5,5.,1%,1&,1#,99999,9999999999,1e400," & Chr$(34) & "a" & Chr$(34) & "b," & Chr$(34) & "a,b" & Chr$(34) & " ,x" & Chr$(34) & "y" & Chr$(34) & "," & Chr$(34) & "a" & vbCrLf & "b" & Chr$(34) & ",x" & vbCrLf & vbCrLf & "y" & vbLf & "z" & vbCr & "w" & vbTab & ",1" & vbTab & "," & vbTab & "2,ä,1,5"
    Open place & "a" For Input As #1
    For i = 1 To 75
        v = "?": Input #1, v: P v: If EOF(1) Then P "end": Exit For
    Next
    Input #1, v: P v
    Close #1
    Input_Variants = Finish()
End Function
Public Function Input_Typed() As String
    Dim i As Integer, l As Long, d As Double, s As String, b As Boolean, t As Date, c As Currency, y As Byte, f As String * 3, g As Single, ll As LongLong, k As Long
    On Error Resume Next
    Begin
    Make "a", "5,40000,1.5,abc," & Chr$(34) & "7" & Chr$(34) & ",#TRUE#,#NULL#,,#2000-01-02#,1 2,-5,&H10, 8 " & vbCrLf
    For k = 1 To 11
        Open place & "a" For Input As #1
        Do Until EOF(1)
            Select Case k
                Case 1: i = 9: Input #1, i: P i
                Case 2: l = 9: Input #1, l: P l
                Case 3: d = 9: Input #1, d: P d
                Case 4: s = "9": Input #1, s: P s
                Case 5: b = True: Input #1, b: P b
                Case 6: t = 9: Input #1, t: P t
                Case 7: c = 9: Input #1, c: P c
                Case 8: y = 9: Input #1, y: P y
                Case 9: f = "9": Input #1, f: P f
                Case 10: g = 9: Input #1, g: P g
                Case 11: ll = 9: Input #1, ll: P ll
            End Select
        Loop
        Close #1: P "--"
    Next
    Input_Typed = Finish()
End Function
Public Function Input_Lines() As String
    Dim s As String, v As Variant, i As Long, n As Variant
    On Error Resume Next
    Begin
    Make "a", "one" & vbCrLf & "two" & vbLf & "three" & vbCr & "four" & vbCrLf & vbCrLf & " six " & vbCrLf & "ä" & ChrW(128) & Chr$(0) & "x" & Chr$(26) & "after" & vbCrLf & "last"
    Open place & "a" For Input As #1
    Do Until EOF(1): Line Input #1, s: P s: If Err.Number Then Exit Do
    Loop
    P Loc(1): P LOF(1): Line Input #1, s: P s: Seek #1, 5: Line Input #1, v: P v: P EOF(1)
    Close #1
    Open place & "a" For Input As #1
    P Input(3, #1): P Input$(4, 1): P Loc(1): P Seek(1): P Input(100, #1): P Input(LOF(1) - Loc(1), #1): P EOF(1): P Input(1, #1): P Input(0, #1): P Input(-1, #1)
    Close #1
    Make "b", "aäb": Open place & "b" For Input As #1: P LenB(InputB(3, #1)): P Loc(1): Close #1
    Open place & "b" For Binary As #1: P Input(2, #1): P Input(5, #1): P EOF(1): P Loc(1): Close #1
    Open place & "b" For Binary As #1: P InputB$(2, #1) = ChrW(&HE461): P AscB(InputB(1, #1)): Close #1
    Input_Lines = Finish()
End Function

' ---- Opening and closing
Public Function Open_All() As String
    Dim n As Variant, s As String
    On Error Resume Next
    Begin
    P FreeFile: P FreeFile(0): P FreeFile(1): P FreeFile(2): Open place & "nope" For Input As #1: P 0: Open place & "nope\x" For Output As #1: P 0
    Open place & "a" For Output As #1: P 0: P FreeFile: P FreeFile(1): P EOF(1): P LOF(1): P Loc(1): P Seek(1): P FileAttr(1): P FileAttr(1, 1): P FileAttr(1, 3): Open place & "b" For Output As #1: P 0: Open place & "a" For Input As #2: P 0: Open place & "a" For Output As #2: P 0: Open place & "a" For Append As #2: P 0: Open place & "a" For Binary As #2: P 0: Close #2
    Line Input #1, s: P 0: Input #1, s: P 0: Put #1, , s: P 0: Get #1, , s: P 0: P Input(1, #1): Print #1, "abc": P LOF(1): P Loc(1): P Seek(1): Close #1: P 0: Close #1: P 0: Print #1, "x": P 0: P EOF(1): P LOF(5): Close #5: P 0: Close #0: P 0: Close #600: P 0
    Open place & "a" For Append As #1: P LOF(1): P Loc(1): P Seek(1): P FileAttr(1): Print #1, "def": Close #1: P Text("a")
    Open place & "a" For Input As #1: P FileAttr(1): P Loc(1): P Seek(1): Print #1, "x": P 0: Write #1, "x": P 0: Open place & "a" For Input As #2: P 0: Open place & "a" For Output As #3: P 0: Open place & "a" For Append As #3: P 0: Open place & "a" For Binary As #3: P 0: Open place & "a" For Random As #4: P 0: P FileAttr(3): P FileAttr(4): Close
    P EOF(1): P FreeFile
    Open place & "a" For Output As #511: P 0: Open place & "b" For Output As #512: P 0: Open place & "b" For Output As #0: P 0: Open place & "b" For Output As #-1: P 0: Open place & "b" For Output As #255: P 0: P FreeFile: P FreeFile(1): Close
    Open place & "c" For Output As #1: Close: P FileLen(place & "c"): Open place & "d" For Binary As #1: Close: P FileLen(place & "d"): Open place & "e" For Random As #1: Close: P FileLen(place & "e"): Open place & "f" For Append As #1: Close: P FileLen(place & "f")
    Open place & "f" For Input Access Read As #1: P 0: Close: Open place & "f" For Binary Access Write As #1: P 0: Get #1, , s: P 0: Close: Open place & "f" For Binary Access Read As #1: P 0: Put #1, , s: P 0: Close
    Open place & "g?" For Output As #1: P 0: Open "" For Output As #1: P 0: Open place For Output As #1: P 0: Open place & "f" For Input Lock Read Write As #1: P 0: Open place & "f" For Input As #2: P 0: Close: Open place & "f" For Input Shared As #1: Open place & "f" For Input Shared As #2: P 0: Close
    Open place & "f" For Random As #1 Len = 0: P 0: Close: Open place & "f" For Random As #1 Len = 32768: P 0: Close: Open place & "f" For Random As #1 Len = 32767: P 0: Close: Open place & "f" For Input As #1 Len = 5: P 0: Close: Open place & "f" For Random As 1 Len = -1: P 0: Close
    n = "7": Open place & "f" For Input As n: P 0: Close n: P 0: Open place & "f" For Input As 7.4: P 0: P LOF(7): Close 7
    Open_All = Finish()
End Function

' ---- Get and Put
Public Function Put_Types() As String
    Dim i As Integer, l As Long, d As Double, g As Single, s As String, b As Boolean, t As Date, c As Currency, y As Byte, f As String * 3, ll As LongLong, m As Small, x(1 To 2) As Integer, z() As Byte, w() As String, o As Object, k As Mixed, e() As Integer
    On Error Resume Next
    Begin
    i = -2: l = 65537: d = 1.5: g = 1.5: s = "aä" & ChrW(8364) & ChrW(1046): b = True: t = #1/2/2000#: c = 1.25: y = 200: f = "xy": ll = 1: m.a = 1: m.b = 2: m.c = 3: m.d = True: x(1) = 1: x(2) = 2: z = "ab": ReDim w(1): w(0) = "p": w(1) = "qr"
    Open place & "a" For Binary As #1
    Put #1, , i: P Loc(1): Put #1, , l: P Loc(1): Put #1, , d: P Loc(1): Put #1, , g: P Loc(1): Put #1, , s: P Loc(1): Put #1, , b: P Loc(1): Put #1, , t: P Loc(1): Put #1, , c: P Loc(1): Put #1, , y: P Loc(1): Put #1, , f: P Loc(1): Put #1, , ll: P Loc(1): Put #1, , m: P Loc(1): Put #1, , x: P Loc(1): Put #1, , z: P Loc(1): Put #1, , w: P Loc(1): Put #1, , e: P Loc(1)
    Close #1: P Hexed("a")
    k.s = "abc": k.f = "wxyz": k.v = 5: k.x(1) = 1: k.x(2) = 2: k.e.a = 7: k.t = 1: k.u = 1
    Open place & "b" For Binary As #1: Put #1, , k: P Loc(1): ReDim k.y(1 To 3): k.y(1) = 9: Put #1, , k: P Loc(1): Close #1: P Hexed("b")
    Open place & "b" For Binary As #1: k.s = "?????": k.f = "": k.v = Empty: k.x(1) = 0: Erase k.y: k.e.a = 0: Get #1, , k: P k.s: P k.f: P k.v: P k.x(1): P k.e.a: P UBound(k.y): Get #1, , k: P k.s: P k.v: P UBound(k.y): P LBound(k.y): P k.y(1): P Loc(1): Close #1
    Put_Types = Finish()
End Function
Public Function Put_Variants() As String
    Dim v As Variant, w As Variant, i As Long, s As String, a As Variant
    On Error Resume Next
    Begin
    a = Array(5, 65537, 1.5, CSng(1.5), CCur(1.25), CDec(1.5), CDate(1), "aä", True, CByte(7), Empty, Null, CVErr(2007), CLngLng(1), Array(1, 2), "")
    Open place & "a" For Binary As #1
    For Each v In a: Put #1, , v: P Loc(1): Next
    Put #1, , CVar("abc"): P Loc(1): Put #1, , 5 + 1: P Loc(1): Put #1, , "lit": P Loc(1)
    Set v = New Collection: Put #1, , v: P Loc(1)
    Close #1: P Hexed("a")
    Open place & "a" For Binary As #1
    For i = 1 To 16: w = "?": Get #1, , w: P w: P Loc(1): Next
    s = "???": Get #1, , s: P s
    Close #1
    Put_Variants = Finish()
End Function
Public Function Put_Records() As String
    Dim i As Integer, s As String, v As Variant, m As Small, d As Double, f As String * 4, x(1 To 2) As Integer, z() As Integer
    On Error Resume Next
    Begin
    Open place & "a" For Random As #1 Len = 10
    P LOF(1): P Loc(1): P Seek(1): P EOF(1): i = 5: Put #1, , i: P Loc(1): P Seek(1): P LOF(1): Put #1, 3, i: P Loc(1): P LOF(1): s = "abc": Put #1, , s: P Loc(1): P LOF(1): s = "abcdefghi": Put #1, , s: P 0: d = 1.5: Put #1, , d: P LOF(1): v = "xy": Put #1, , v: P LOF(1): v = 7: Put #1, 2, v: P LOF(1): f = "abcd": Put #1, , f: P Loc(1): P LOF(1): m.a = 1: m.b = 2: m.c = 3: m.d = True: Put #1, , m: P Loc(1): P LOF(1): x(1) = 3: Put #1, , x: P Loc(1): ReDim z(1): z(0) = 4: Put #1, , z: P Loc(1): P LOF(1)
    i = 0: Get #1, 1, i: P i: P Loc(1): P EOF(1): s = "": Get #1, 4, s: P s: v = Empty: Get #1, 2, v: P v: Get #1, 99, i: P i: P EOF(1): P Loc(1): P Seek(1): s = "keep": Get #1, 99, s: P s: P EOF(1): Get #1, 0, i: P 0: Get #1, -1, i: P 0: Seek #1, 2: P Seek(1): P Loc(1): Seek #1, 0: P 0: Put #1, 0, i: P 0
    Close #1: P FileLen(place & "a"): P Hexed("a")
    Open place & "b" For Random As #1: s = String$(126, "x"): Put #1, , s: P 0: P LOF(1): s = String$(127, "x"): Put #1, , s: P 0: P LOF(1): Close
    Put_Records = Finish()
End Function
Public Function Get_Binary() As String
    Dim i As Integer, s As String, b() As Byte, l As Long, f As String * 3, x(1 To 3) As Integer, v As Variant, bo As Boolean, y As Byte
    On Error Resume Next
    Begin
    Make "a", "abcdef"
    Open place & "a" For Binary As #1: P EOF(1): P LOF(1): Get #1, , i: P i: P Loc(1): P Seek(1): s = "??": Get #1, , s: P s: s = "": Get #1, , s: P s: P Loc(1): s = "?????": Get #1, , s: P s: P EOF(1): P Loc(1): Get #1, , i: P i: P EOF(1): Get #1, 1, l: P l: P EOF(1): Seek #1, 6: Get #1, , l: P l: P EOF(1): P Loc(1)
    Get #1, 2, f: P f: Get #1, 5, f: P f: ReDim b(2): Get #1, 4, b: P b(2): Get #1, 1, x: P x(3): Get #1, 5, x: P x(1): P x(2): Get #1, 10, i: P i: P Loc(1): P EOF(1): Get #1, 1, bo: P bo: P CInt(bo)
    Put #1, 10, y: P LOF(1): Put #1, 3, "ZZ": P LOF(1): Close #1: P Hexed("a")
    Open place & "a" For Binary As #1: Put #1, , "": P LOF(1): Close
    Get_Binary = Finish()
End Function

' ---- Files and folders
Private Function Found(ByVal pattern As String, Optional ByVal attributes As Long) As String
    Dim s As String
    On Error Resume Next
    s = Dir$(place & pattern, attributes)
    If Err.Number Then Found = "E" & Err.Number: Err.Clear: Exit Function
    Do While Len(s): Found = Found & s & "|": s = Dir$: Loop
End Function
Public Function Dir_All() As String
    Dim s As String
    On Error Resume Next
    Begin
    Make "b.txt", "bb": Make "a.txt", "a": Make "C.TXT", "ccc": Make "d.bas", "": Make "e", "": Make "long name.txt", "": Make "x.tar.gz", "": MkDir place & "sub": MkDir place & "sub.dir": Make "hidden.txt", "": SetAttr place & "hidden.txt", vbHidden: Make "read.txt", "": SetAttr place & "read.txt", vbReadOnly
    P Found("*"): P Found("*.*"): P Found("*.txt"): P Found("*.TXT"): P Found("?.txt"): P Found("*."): P Found("*", vbDirectory): P Found("*", vbHidden): P Found("*", vbHidden Or vbDirectory): P Found("a.txt"): P Found("A.TXT"): P Found("nope"): P Found("nope\x"): P Found("sub"): P Found("sub", vbDirectory): P Found("sub\", vbDirectory): P Found("", vbDirectory): P Found(""): P Found("*.t*"): P Found("*a*"): P Found("*.tar.gz"): P Found("*.gz"): P Found("?"): P Found("??????"): P Found("*", vbReadOnly): P Found("read.txt"): P Found("hidden.txt"): P Found("<>"): P Found("*.txt|"): P Found("a.*"): P Found(".")
    s = Dir$(place & "nope"): P s: s = Dir$: P s: s = Dir$(place & "a.txt"): P s: s = Dir$: P s: s = Dir$: P s
    P FileLen(place & "b.txt"): P FileLen(place & "nope"): P FileLen(place & "sub"): P TypeName(FileDateTime(place & "b.txt")): P FileDateTime(place & "nope"): P GetAttr(place & "b.txt"): P GetAttr(place & "sub"): P GetAttr(place & "hidden.txt"): P GetAttr(place & "nope"): P GetAttr(place & "read.txt"): SetAttr place & "read.txt", vbNormal: P GetAttr(place & "read.txt"): SetAttr place & "nope", 0: P 0: SetAttr place & "a.txt", 64: P 0: SetAttr place & "a.txt", vbDirectory: P 0: P GetAttr(place & "*"): P GetAttr("")
    Dir_All = Finish()
End Function
Public Function Folder_All() As String
    Dim s As String
    On Error Resume Next
    Begin
    MkDir place & "s": P 0: MkDir place & "s": P 0: MkDir place & "x\y": P 0: MkDir "": P 0: MkDir place & "a?b": P 0: RmDir place & "nope": P 0: Make "s\f", "x": RmDir place & "s": P 0: Kill place & "s\f": P 0: RmDir place & "s": P 0: RmDir "": P 0
    Make "a", "aa": Make "b", "b": FileCopy place & "a", place & "b": P 0: P Text("b"): FileCopy place & "nope", place & "c": P 0: FileCopy place & "a", place & "x\c": P 0: FileCopy place & "a", place & "a": P 0: FileCopy place & "a", place: P 0: Open place & "a" For Input As #1: FileCopy place & "a", place & "c": P 0: Close
    Name place & "a" As place & "n": P 0: P Found("*"): Name place & "nope" As place & "m": P 0: Name place & "n" As place & "b": P 0: MkDir place & "d": Name place & "d" As place & "e": P 0: P Found("*", vbDirectory): Name place & "n" As place & "e\n": P 0: P Text("e\n"): Name place & "e\n" As place & "zz\n": P 0: Name place & "e\n" As place & "e\N": P 0: P Found("e\*")
    Kill place & "nope": P 0: Kill place & "*.zip": P 0: Make "k1.x", "": Make "k2.x", "": Kill place & "k?.x": P 0: P Found("k*"): Kill place & "e": P 0: Make "r", "": SetAttr place & "r", vbReadOnly: Kill place & "r": P 0: SetAttr place & "r", 0: Open place & "r" For Input As #1: Kill place & "r": P 0: Name place & "r" As place & "r2": P 0: Close: Kill place & "": P 0: Kill "": P 0: Kill place & "x\*": P 0
    ChDir place: P 0: P CurDir = Left$(place, Len(place) - 1): P CurDir("C") = CurDir$: P 0: Open "rel" For Output As #1: Close: P Found("rel"): ChDir "e": P 0: P Mid$(CurDir, Len(place) + 1): P Dir("*"): ChDir "..": P Mid$(CurDir & "\", Len(place) + 1): ChDir "nope": P 0: ChDir "": P 0: P Dir$("rel"): P Dir$(".\rel"): P FileLen("e\..\rel"): ChDrive "C": P 0: ChDrive "": P 0: ChDrive "1": P 0: P CurDir("1"): P CurDir("")
    Folder_All = Finish()
End Function

' ---- Scripting.FileSystemObject
Public Function Fso_Paths() As String
    Dim o As Object, p1 As Variant
    On Error Resume Next
    Set o = CreateObject("Scripting.FileSystemObject"): P TypeName(o)
    For Each p1 In Array("C:\a\b.txt", "C:\a\b", "C:\a\", "C:\", "C:", "C:a", "a", "a.b.c", ".x", "x.", "", "\\srv\share\x\y.z", "\\srv\share", "\\srv", "\a\b", "..\b", "a/b/c.d", "C:/a/b.c", "a\\b", "a b.c d", "C:\a\..\b.txt", "C:\a\.", "http://x/y.z")
        P o.GetFileName(p1): P o.GetBaseName(p1): P o.GetExtensionName(p1): P o.GetParentFolderName(p1): P o.GetDriveName(p1)
    Next
    P o.BuildPath("a", "b"): P o.BuildPath("a\", "b"): P o.BuildPath("a", "\b"): P o.BuildPath("a\", "\b"): P o.BuildPath("C:", "b"): P o.BuildPath("", "b"): P o.BuildPath("a", ""): P o.BuildPath("a/", "b"): P o.BuildPath("a", "/b"): P o.BuildPath("C:\", "b")
    P o.GetAbsolutePathName("C:\a\..\b"): P o.GetAbsolutePathName("C:\a\.\b\"): P o.GetAbsolutePathName("C:/a/b"): P o.GetAbsolutePathName("C:\..\a"): P o.GetAbsolutePathName("C:\a*\b?"): P o.GetAbsolutePathName("C:\a\\b"): P o.GetAbsolutePathName("C:\a. \b."): P o.GetTempName Like "rad?????.tmp"
    P o.DriveExists("C"): P o.DriveExists("C:"): P o.DriveExists("C:\"): P o.DriveExists("C:\Windows"): P o.DriveExists("1"): P o.DriveExists(""): P TypeName(o.Drives): P TypeName(o.GetDrive("C")): P o.GetDrive("C").Path: P o.GetDrive("c:").DriveLetter: P o.GetDrive("C:\").RootFolder.Path: P o.GetDrive("1:").Path: P o.GetDrive("C").IsReady: P o.GetDrive("C").DriveType: P o.GetSpecialFolder(5).Path
    Fso_Paths = Done()
End Function
Public Function Fso_Files() As String
    Dim o As Object, d As Object, x As Object, s As String, t As Object, v As Variant
    On Error Resume Next
    Begin
    Set o = CreateObject("Scripting.FileSystemObject"): Make "a.txt", "abc": MkDir place & "s": Make "s\b.x", "12": MkDir place & "s\t"
    P o.FileExists(place & "a.txt"): P o.FileExists(place & "s"): P o.FileExists(place & "nope"): P o.FileExists(""): P o.FolderExists(place & "s"): P o.FolderExists(place & "s\"): P o.FolderExists(place & "a.txt"): P o.FolderExists(""): P o.FileExists(place & "*.txt")
    Set x = o.GetFile(place & "a.txt"): P TypeName(x): P x: P x.Path: P x.Name: P x.Size: P TypeName(x.Size): P x.ParentFolder.Path: P x.Drive.Path: P x.Attributes: P TypeName(x.DateLastModified): P x.ShortName: P o.GetFile(place & "nope").Name: P o.GetFile(place & "s").Name
    Set d = o.GetFolder(place & "s"): P TypeName(d): P d: P d.Name: P d.Size: P TypeName(d.Size): P d.Files.Count: P d.SubFolders.Count: P TypeName(d.Files): P TypeName(d.SubFolders): P d.IsRootFolder: P d.ParentFolder.Name = o.GetFolder(place).Name: P d.Attributes: P d.Files("b.x").Name: P d.Files("nope").Name: P d.Files(1).Name: P d.SubFolders("t").Name: P d.SubFolders.Item("t").Path: P o.GetFolder(place & "nope").Name: P o.GetFolder(place & "a.txt").Name
    For Each x In d.Files: P x.Name: Next
    For Each x In o.GetFolder(place).SubFolders: P x.Name: Next
    o.CopyFile place & "a.txt", place & "c.txt": P 0: o.CopyFile place & "a.txt", place & "c.txt", False: P 0: o.CopyFile place & "a.txt", place & "s": P 0: o.CopyFile place & "a.txt", place & "s\": P 0: o.CopyFile place & "*.txt", place & "s\": P 0: P Found("s\*"): o.CopyFile place & "*.zip", place & "s\": P 0: o.CopyFile place & "nope", place & "z": P 0: o.CopyFile place & "a.txt", place & "zz\": P 0
    o.MoveFile place & "c.txt", place & "m.txt": P 0: P Found("*"): o.MoveFile place & "m.txt", place & "a.txt": P 0: o.MoveFile place & "m.txt", place & "s\": P 0: P Found("s\*"): o.MoveFile place & "nope", place & "z": P 0
    o.DeleteFile place & "s\*.txt": P 0: P Found("s\*"): o.DeleteFile place & "nope": P 0: o.DeleteFile place & "*.zip": P 0: SetAttr place & "s\b.x", vbReadOnly: o.DeleteFile place & "s\b.x": P 0: o.DeleteFile place & "s\b.x", True: P 0
    Set d = o.CreateFolder(place & "new"): P d.Name: o.CreateFolder place & "new": P 0: o.CreateFolder place & "q\r": P 0: o.CreateFolder place & "a.txt": P 0: Set d = o.GetFolder(place).SubFolders.Add("added"): P d.Name: d.Name = "renamed": P d.Name: P Found("*", vbDirectory)
    o.CopyFolder place & "s", place & "s2": P 0: P Found("s2\*", vbDirectory): o.CopyFolder place & "s", place & "s2": P 0: P Found("s2\*", vbDirectory): o.CopyFolder place & "s", place & "s2\": P 0: P Found("s2\*", vbDirectory): o.CopyFolder place & "nope", place & "z": P 0: o.MoveFolder place & "s2", place & "s3": P 0: P Found("s3\*", vbDirectory): o.MoveFolder place & "nope", place & "z": P 0: o.MoveFolder place & "s3", place & "s": P 0
    o.DeleteFolder place & "s3": P 0: o.DeleteFolder place & "s3": P 0: o.DeleteFolder place & "s*": P 0: P Found("*", vbDirectory): o.DeleteFolder place & "new\": P 0
    Set x = o.GetFile(place & "a.txt"): x.Name = "z.txt": P x.Name: P x.Path: x.Copy place & "y.txt": P Found("*"): x.Move place & "w.txt": P x.Path: P Found("*"): x.Delete: P Found("*"): P x.Name: P x.Size: x.Name = "a\b": P 0: Set x = o.GetFile(place & "y.txt"): x.Name = "a?b": P 0: x.Name = "": P 0: x.Attributes = 1: P GetAttr(place & "y.txt"): x.Attributes = 0: P x.Attributes: x.Attributes = 64: P 0
    Fso_Files = Finish()
End Function
Public Function Fso_Texts() As String
    Dim o As Object, t As Object, s As String
    On Error Resume Next
    Begin
    Set o = CreateObject("Scripting.FileSystemObject")
    Set t = o.CreateTextFile(place & "a"): P TypeName(t): P t.Line: P t.Column: t.Write "abc": P t.Line: P t.Column: t.WriteLine "def": P t.Line: P t.Column: t.WriteBlankLines 2: P t.Line: t.WriteLine: t.Write 5: t.Write "x" & vbLf & "yz": P t.Line: P t.Column: P t.AtEndOfStream: P t.ReadLine: P t.ReadAll: t.Close: P 0: t.Close: P 0: t.Write "x": P 0: P t.Line: P Text("a")
    Set t = o.OpenTextFile(place & "a"): P t.Line: P t.Column: P t.AtEndOfStream: P t.AtEndOfLine: P t.Read(2): P t.Column: P t.AtEndOfLine: P t.ReadLine: P t.Line: P t.Column: P t.AtEndOfLine: P t.Read(2): P t.Line: t.Skip 1: P t.Line: P t.Column: t.SkipLine: P t.Line: P t.ReadAll: P t.AtEndOfStream: P t.ReadLine: P t.ReadAll: P t.Read(1): t.Write "x": P 0: t.Close
    Set t = o.OpenTextFile(place & "nope"): P 0: Set t = o.OpenTextFile(place & "nope", 2): P 0: Set t = o.OpenTextFile(place & "new", 2, True): P 0: t.Write "1": t.Close: Set t = o.OpenTextFile(place & "new", 8): t.Write "2": P t.Line: P t.Column: t.Close: P Text("new"): Set t = o.OpenTextFile(place & "new", 5): P 0: Set t = o.CreateTextFile(place & "new", False): P 0: Set t = o.CreateTextFile(place & "zz\x"): P 0
    Set t = o.CreateTextFile(place & "u", True, True): t.WriteLine "aä" & ChrW(8364): t.Close: P Hexed("u"): Set t = o.OpenTextFile(place & "u", 1, False, -1): P t.ReadLine: t.Close: Set t = o.OpenTextFile(place & "u", 1, False, 0): P t.ReadAll: t.Close: Set t = o.OpenTextFile(place & "u", 1, False, -2): P t.ReadAll: t.Close: Set t = o.OpenTextFile(place & "u", 8, False, -1): t.Write "z": t.Close: P Hexed("u"): Set t = o.OpenTextFile(place & "u", 8, False, 0): t.Write "z": t.Close: P Hexed("u")
    Set t = o.CreateTextFile(place & "n"): t.Write "aä": P 0: t.Write ChrW(8364): P 0: t.Write ChrW(1046): P 0: t.Write "b": t.Close: P Hexed("n")
    Make "e", "": Set t = o.OpenTextFile(place & "e"): P t.AtEndOfStream: P t.AtEndOfLine: P t.ReadAll: P t.ReadLine: t.Close: Make "l", "a" & vbCr & "b" & vbLf & "c" & vbCrLf & vbCrLf & "d": Set t = o.OpenTextFile(place & "l"): Do Until t.AtEndOfStream: P t.ReadLine: P t.Line: Loop
    t.Close: Set t = o.GetFile(place & "l").OpenAsTextStream: P t.Read(100): P t.Read(1): t.Close: Set t = o.GetFile(place & "l").OpenAsTextStream(2): t.Write "over": t.Close: P Text("l"): Set t = o.GetFile(place & "l").OpenAsTextStream(1): t.Skip 100: P 0: P t.AtEndOfStream: t.SkipLine: P 0: t.Close
    Set t = o.GetFolder(place).CreateTextFile("viafolder"): t.Close: P Found("via*"): Kill place & "l": P 0: Set t = o.OpenTextFile(place & "a", 1): Set t = Nothing: Kill place & "a": P 0
    Fso_Texts = Finish()
End Function

' ---- More on Print, Write, Input #, Line Input # and Open
Private Function Printed(ByVal n As Integer) As String
    Close #1: Printed = Text("p"): Open place & "p" For Output As #1
End Function
Public Function Print_Zones() As String
    Dim i As Long, s As String, w As Variant
    On Error Resume Next
    Begin
    Open place & "p" For Output As #1
    For Each w In Array(13, 14, 15, 27, 28, 29, 30, 42)
        Print #1,: Close #1: Open place & "p" For Output As #1: Width #1, w: Print #1, "a", "b", "c": P w & Printed(1)
        Width #1, w: Print #1, "abc", , "d": P Printed(1)
        Width #1, w: Print #1, "abcdefghijklmnop", "d": P Printed(1)
        Width #1, w: Print #1, "a"; Tab(w); "b"; Tab(w + 1); "c"; Tab(3 * w + 2); "d": P Printed(1)
        Width #1, w: Print #1, "ab"; Spc(w - 2); "c"; Spc(w - 1); "d"; Spc(w); "e"; Spc(w + 3); "f": P Printed(1)
        Width #1, w: Print #1, "abc"; Tab; "d"; Tab; "e": P Printed(1)
    Next
    For i = 0 To 31
        Print #1, "a" & Chr$(i) & "b", "x": s = Printed(1): Print_Zones = Print_Zones & i & ":" & InStr(s, "x") - InStr(s, "b") & " "
    Next
    P Print_Zones: Print #1, "a" & Chr$(127) & Chr$(160) & Chr$(173) & "b", "x": s = Printed(1): P InStr(s, "x") - InStr(s, "b")
    Print #1, "abc"; Tab(3); "x": P Printed(1): Print #1, "abc"; Tab(4); "x": P Printed(1): Print #1, "abc"; Tab(40000); "x": P 0: P Len(Printed(1)): Print #1, "abc"; Spc(-5); "x": P Printed(1): Print #1, "abc"; Spc(1.5); "x"; Tab("9"); "y": P Printed(1)
    Print #1, #12:00:00 AM#; #1/1/1900#; 0.5; -0.5; "x"; 1E-20; 100000000000000000000#; Date - Date; "x": P Printed(1)
    Print #1, "a";: Print #1, 5;: Print #1, , 6;: P Printed(1): Print #1, "a"; "b", ; "c"; , ; "d";: P Printed(1)
    Print_Zones = Finish()
End Function
Public Function Write_More() As String
    Dim v As Variant, o As Object
    On Error Resume Next
    Begin
    Open place & "p" For Output As #1
    Write #1, Tab(10), "x": P Printed(1): Write #1, Tab(10); "x", Tab(20); "y": P Printed(1): Write #1, Spc(3), "x"; Spc(2); "y": P Printed(1): Write #1, "x"; Tab(1); "y": P Printed(1): Write #1, "x", Tab, "y"; Tab; "z": P Printed(1): Write #1, "x"; Spc(2): P Printed(1): Write #1, Spc(2);: P Printed(1): Write #1, "x"; Tab(20);: P Printed(1)
    Write #1, 1;: Write #1, 2;: P Printed(1): Write #1, 1,: Write #1, , 2: P Printed(1): Write #1, ; "x"; ; "y": P Printed(1): Write #1, , , "x": P Printed(1)
    Width #1, 10: Write #1, "abcdef", "ghijkl", 12345: P Printed(1): Write #1, 0.25, CCur(0.25), CDec(0.25), CSng(0.25), -0.25, 0.00001, 123456789012345678#, 0, 0.1 + 0.2, 1 / 3, CCur(-0.0001), 1E+15, 1E+16: P Printed(1)
    Write #1, #1/2/1800 6:00:00 AM#, CDate(-1.5), CDate(0.999999), CDate(1.0000001), CDate(2958465), #1/2/2000 11:59:59 PM#: P Printed(1): Write #1, Empty; "x"; Empty; Null: P Printed(1): Write #1, "a" & Chr$(0) & "b" & vbTab & "c": P Printed(1): v = Array(1): Write #1, v: P 0: Set v = Nothing: Write #1, v: P 0: Write #1, o: P 0: P Printed(1)
    Write_More = Finish()
End Function
Private Sub Take(ByVal text As String, ByVal kinds As String)
    Dim v As Variant, i As Integer, d As Double, b As Boolean, t As Date, s As String, r As String, k As Long, n As Long
    On Error Resume Next
    For k = 1 To Len(kinds)
        Make "i", text: Open place & "i" For Input As #1
        v = "?": i = 9: d = 9: b = True: t = 9: s = "?": Err.Clear
        Select Case Mid$(kinds, k, 1)
            Case "V": Input #1, v: r = r & "V " & Show(v)
            Case "I": Input #1, i: r = r & "I " & Show(i)
            Case "D": Input #1, d: r = r & "D " & Show(d)
            Case "B": Input #1, b: r = r & "B " & Show(b)
            Case "T": Input #1, t: r = r & "T " & Show(t)
            Case "$": Input #1, s: r = r & "$ " & Show(s)
        End Select
        n = Err.Number: Err.Clear: r = r & IIf(n, " E" & n, "")
        s = "?": Line Input #1, s: n = Err.Number: Err.Clear: r = r & " <" & s & IIf(n, "E" & n, "") & "> ": Close #1
    Next
    P r
End Sub
Public Function Input_Odd() As String
    Dim x As Variant
    On Error Resume Next
    Begin
    For Each x In Array("1.23456,r", "123456789012.5,r", "922337203685477.5807,r", "922337203685478.5,r", "1.50,r", "-0,r", "-,r", "+,r", ".,r", "-.5,r", "&,r", "&H,r", "&HG,r", "&HFFFF,r", "&HFFFF&,r", "&H1FFFF,r", "&HFFFFFFFF,r", "&H1FFFFFFFF,r", "&O777,r", "&777,r", "&h1f,r", "12 abc,r", "12abc,r", "1-2,r", "1/2/2000,r", "3:04,r", "12:30 PM,r", "1 ,r", " 1 , r", "1;r")
        Take x, "V"
    Next
    For Each x In Array("1e5,r", "1E5,r", "1e+5,r", "1e-5,r", "1e,r", "1e+,r", "1d,r", "1d2,r", "1.5e3,r", "0.1,r", ".1,r", "1!,r", "1.5!,r", "1@,r", "1.5@,r", "1.5%,r", "1.5&,r", "1^,r", "32767,r", "32768,r", "-32768,r", "2147483647,r", "2147483648,r", "-2147483648,r", "1%x,r", "0x10,r", "01,r", "--1,r", "-abc,r", "- 1,r", "+ 1,r", "1.,r", "1..2,r", "0,r", "1,r", "-1,r", "True,r", "False,r", "$5,r", "(5),r", "12345678901234567890,r", "0.30000000000000004,r", "1.7976931348623157e308,r", "1e309,r")
        Take x, "V"
    Next
    Input_Odd = Finish()
End Function
Public Function Input_Texts() As String
    Dim x As Variant, q As String
    On Error Resume Next
    Begin
    q = Chr$(34)
    For Each x In Array("1" & vbTab & "r", "1" & vbLf & "r", "1" & vbCr & "r", "abc" & vbLf & "r", "abc " & vbTab & " ,r", "a b  c,r", q & "abc", q & "abc" & q & " r", q & "abc" & q & "x,r", q & "a" & q & q & "b" & q & ",r", "a" & q & "b,c" & q & "d,r", q & q & ",r", q & " a " & q & " ,r", q & "a" & vbTab & "b" & vbLf & "c" & q & vbTab & ",r", "#TRUE# ,r", "#TRUE#x,r", "#true#,r", "#True,r", "# TRUE #,r", "#TRUE #,r")
        Take x, "V$"
    Next
    For Each x In Array("#ERROR 5#,r", "#ERROR -5#,r", "#ERROR 70000#,r", "#ERROR x#,r", "#ERROR#,r", "#1/2/2000 3:04 PM#,r", "#2000-13-01#,r", "#2000-1-2#,r", "#12:00 AM#,r", "#1.5#,r", "#a,b#,r", "#2000-01-02,r", "#Jan 2 2000#,r", "##,r", "#NULL#,r", "#NULL# #TRUE#,r")
        Take x, "V$"
    Next
    For Each x In Array(Chr$(26) & "x", "x" & Chr$(26) & "y", "x" & Chr$(0) & "y,r", Chr$(0) & ",r", "", ",r", " ", " ,r", vbCrLf, vbCrLf & vbCrLf & "r", vbLf & "r", vbTab & "r", "  x  ,r", Chr$(160) & "x" & Chr$(160) & ",r", "'a,r", "a;b,r", "true,r", "null,r", "empty,r")
        Take x, "V$"
    Next
    Input_Texts = Finish()
End Function
Public Function Input_Kinds() As String
    Dim x As Variant, q As String
    On Error Resume Next
    Begin
    q = Chr$(34)
    For Each x In Array("0,r", "1,r", "-1,r", "1.4,r", "True,r", "#TRUE#,r", "#FALSE#,r", "#NULL#,r", "#ERROR 5#,r", "#2000-01-02#,r", "&H10,r", "&HFFFF,r", "&H0,r", "&H12345,r", "1x,r", "x1,r", "1 2,r", "1e2,r", "1e400,r", "1/2/2000,r", q & "5" & q & ",r", q & "1/2/2000" & q & ",r")
        Take x, "IDBT"
    Next
    For Each x In Array("$5,r", "", ",r", " ,r", vbCrLf & "r", "5%,r", "5&,r", "0.5,r", "1.5,r", "2.5,r", "-0.5,r", "#1:02#,r", "#3#,r", "99999,r", "5" & vbLf & "r", "5" & vbTab & "r", "- 5,r", "+5,r")
        Take x, "IDBT"
    Next
    Input_Kinds = Finish()
End Function
Public Function Line_More() As String
    Dim s As String, x As Variant, i As Long, r As String
    On Error Resume Next
    Begin
    For Each x In Array(Chr$(0), "a" & Chr$(0) & "b", Chr$(0) & Chr$(0) & "x" & Chr$(1) & Chr$(31) & Chr$(127) & Chr$(129), "a" & vbCr & "b", "a" & vbCr & vbCr & "b", "a" & vbLf & vbCr & "b", "a" & vbCrLf, "a" & Chr$(26) & "b" & vbCrLf & "c", Chr$(26), "", vbCrLf, "ä" & Chr$(0) & "ä")
        Make "i", x: Open place & "i" For Input As #1: r = ""
        For i = 1 To 4: s = "?": Line Input #1, s: r = r & "<" & s & IIf(Err.Number, "E" & Err.Number, "") & ">" & EOF(1) & " ": Err.Clear: Next
        Close #1: P r
        Open place & "i" For Input As #1: s = "?": s = Input$(LOF(1), #1): r = "<" & s & IIf(Err.Number, "E" & Err.Number, "") & ">": Err.Clear: Close #1: P r
        Open place & "i" For Binary As #1: s = "?": Line Input #1, s: r = "<" & s & IIf(Err.Number, "E" & Err.Number, "") & ">" & EOF(1): Err.Clear: s = "?": Input #1, s: r = r & "<" & s & IIf(Err.Number, "E" & Err.Number, "") & ">" & EOF(1): Err.Clear: Close #1: P r
    Next
    Line_More = Finish()
End Function
Public Function Places_All() As String
    Dim s As String, x As Variant, r As String, n As Long
    On Error Resume Next
    Begin
    Make "a", String$(600, "x")
    For Each x In Array(0, 1, 126, 127, 128, 129, 255, 256, 257, 384, 599, 600)
        Open place & "a" For Input As #1: If x Then s = Input$(x, #1)
        r = r & x & ":" & Loc(1) & "/" & Seek(1) & "/" & EOF(1) & " ": Close #1
    Next
    P r: r = ""
    For Each x In Array(0, 1, 127, 128, 129, 255, 256, 511, 512, 513, 600, 1024, 1025, 5000)
        Open place & "b" For Output As #1: Print #1, String$(x, "x");: r = r & x & ":" & Loc(1) & "/" & Seek(1) & "/" & LOF(1) & "/" & FileLen(place & "b") & " ": Close #1
    Next
    P r: r = "": Make "b", "12345"
    For Each x In Array(0, 1, 127, 128, 512, 600)
        Open place & "b" For Append As #1: Print #1, String$(x, "x");: r = r & x & ":" & Loc(1) & "/" & Seek(1) & "/" & LOF(1) & " ": Close #1
    Next
    P r: Open place & "a" For Input As #1: Seek #1, 300: P Loc(1): P Seek(1): s = Input$(2, #1): P Loc(1): P Seek(1): Seek #1, 1000: P 0: P Loc(1): P Seek(1): P EOF(1): Seek #1, 1: P EOF(1): Line Input #1, s: P Len(s): P Loc(1): P Seek(1): P EOF(1): Close
    Open place & "b" For Output As #1: Print #1, "abcdef";: Seek #1, 3: P 0: Print #1, "X";: P Seek(1): P LOF(1): Seek #1, 20: Print #1, "Y";: P LOF(1): Close: P Hexed("b")
    Open place & "b" For Append As #1: Seek #1, 1: P 0: P Seek(1): Print #1, "Z";: P Seek(1): Close: P Hexed("b")
    Open place & "a" For Binary As #1: P Loc(1): Seek #1, 300: P Loc(1): P Seek(1): Seek #1, 2000: P LOF(1): P EOF(1): P Loc(1): Close
    Places_All = Finish()
End Function
Private Sub Opening(ByVal mode As String, ByVal n As Integer)
    Select Case mode
        Case "I": Open place & "a" For Input As #n
        Case "O": Open place & "a" For Output As #n
        Case "A": Open place & "a" For Append As #n
        Case "B": Open place & "a" For Binary As #n
        Case "R": Open place & "a" For Random As #n
    End Select
End Sub
Public Function Open_More() As String
    Dim s As String, x As Variant, i As Integer
    On Error Resume Next
    Begin
    Make "a", "abc"
    For Each x In Array(512, 513, 1000, 32767, 32768, 255, 256, 0, -1)
        Open place & "a" For Input As x: P 0: Close x: P 0
    Next
    For Each x In Array(512, 513, 600, 1000, 32767, 40000, 0, -1, 5)
        Close x: P 0: Print #x, "x": P 0: P EOF(x): P 0
    Next
    P FreeFile(-1): P FreeFile("1"): P FreeFile(Null): P FreeFile(3)
    Open place & "a" For Binary Access Write As #1: s = "??": Get #1, 1, s: P 0: P s: s = "Z": Put #1, 1, s: P 0: Close
    Open place & "a" For Binary Access Read As #1: s = "??": Get #1, 1, s: P s: s = "Y": Put #1, 1, s: P 0: Print #1, "x": P 0: Close: P Text("a")
    Open place & "a" For Binary As #1: Print #1, "x": P 0: Write #1, "x": P 0: s = "": Line Input #1, s: P s: Seek #1, 1: Input #1, s: P s: Close: P Text("a")
    Open place & "a" For Random As #1: s = "": Line Input #1, s: P 0: Input #1, s: P 0: Print #1, "x": P 0: P Input$(1, #1): P 0: Close
    For Each x In Array("II", "IB", "IR", "IO", "IA", "BB", "BI", "BR", "BO", "BA", "RR", "RI", "OI", "OB", "AI", "AA", "AB", "RO")
        Opening Left$(x, 1), 1: Opening Mid$(x, 2), 2: P 0: Close
    Next
    Make "a", "abc": Open place & "a" For Binary Lock Read As #1: Open place & "a" For Binary As #2: P 0: Close: Open place & "a" For Binary Lock Write As #1: Open place & "a" For Binary As #2: P 0: Open place & "a" For Input As #3: P 0: Close: Open place & "a" For Binary Shared As #1: Open place & "a" For Binary Lock Read Write As #2: P 0: Close: Open place & "a" For Output Lock Read Write As #1: P FileLen(place & "a"): Kill place & "a": P 0: Close
    Open place & "s" For Output As #1: Close: SetAttr place & "s", vbReadOnly: Open place & "s" For Output As #1: P 0: Open place & "s" For Append As #1: P 0: Open place & "s" For Binary As #1: P 0: Close: Open place & "s" For Binary Access Read Write As #1: P 0: Close: Open place & "s" For Random As #1: P 0: Close: Open place & "s" For Input As #1: P 0: Close: SetAttr place & "s", vbNormal
    MkDir place & "d": Open place & "d" For Input As #1: P 0: Open place & "d" For Output As #1: P 0: Open place & "d" For Binary As #1: P 0: Open place & "d" For Append As #1: P 0: Open place & "d\" For Input As #1: P 0: Open place & "nope\" For Input As #1: P 0: Open place & "a*" For Input As #1: P 0: Open place & "a" & Chr$(0) & "b" For Output As #1: P 0: Close: Open "" For Input As #1: P 0: Open " " For Input As #1: P 0: Open "Q:\x" For Input As #1: P 0: Open "Q:\x" For Output As #1: P 0: Open place & "a:b:c" For Output As #1: P 0: Open place & String$(300, "x") For Output As #1: P 0: Open place & "e ." For Output As #1: P 0: Close: P Found("e*")
    Open_More = Finish()
End Function
Public Function Records_More() As String
    Dim v As Variant, w As Variant, a() As Variant, d As Date, s As String, b As Boolean, i As Integer, m(1 To 2) As Small, n(1) As Mixed, y(1) As Byte, t As String * 3, z As Small, q() As Small
    On Error Resume Next
    Begin
    Open place & "a" For Random As #1 Len = 40
    v = 5: Put #1, , v: P LOF(1): Put #1, , 5: P LOF(1): Put #1, , "ab": P LOF(1): v = Array(1, "x"): Put #1, , v: P LOF(1): ReDim a(1): a(0) = 1: a(1) = "x": Put #1, , a: P LOF(1): Put #1, , t: P LOF(1): Put #1, , y: P LOF(1): Put #1, , m: P LOF(1): Put #1, , v(1): P LOF(1): Put #1, , z.b: P LOF(1): Put #1, , i + 1&: P LOF(1): Put #1, , Null: P LOF(1): Put #1, , Empty: P LOF(1): Close #1: P Hexed("a")
    Open place & "a" For Binary As #1: P Loc(1): Put #1, , v: P Loc(1): Put #1, , a: P Loc(1): Put #1, , n: P Loc(1): Put #1, , q: P Loc(1): ReDim q(2): Put #1, , q: P Loc(1): Put #1, , m: P Loc(1): Put #1, , b: P Loc(1): Put #1, , #1/2/2000#: P Loc(1): Close
    Open place & "a" For Binary As #1: Get #1, , w: P w: P Loc(1): ReDim a(1): Get #1, , a: P a(0): P a(1): P Loc(1): Close
    Make "b", "abä": Open place & "b" For Binary As #1: Get #1, , b: P CInt(b): P b = True: P b And 1: If b Then P "yes"
    P CStr(b): Close
    Make "c", Chr$(200) & Chr$(0) & "xyz": Open place & "c" For Binary As #1: Get #1, , w: P 0: P w: Seek #1, 1: Close
    Make "c", Chr$(8) & Chr$(0) & Chr$(255) & Chr$(255) & "xyz": Open place & "c" For Binary As #1: w = 1: Get #1, , w: P 0: P Len(w): P Loc(1): Close
    Make "c", Chr$(9) & Chr$(0) & "xyzxyz": Open place & "c" For Binary As #1: Get #1, , w: P 0: Close: Make "c", Chr$(2) & Chr$(32) & Chr$(1) & Chr$(0) & Chr$(2) & String$(3, 0) & Chr$(1) & String$(3, 0) & Chr$(5) & Chr$(0) & Chr$(6) & Chr$(0): Open place & "c" For Binary As #1: Get #1, , w: P w: P LBound(w): Close
    Open place & "d" For Random As #1 Len = 5: s = "abc": Put #1, , s: P 0: Put #1, , "abcd": P 0: s = "?": Get #1, 1, s: P s: Get #1, 2, i: P i: P Seek(1): Seek #1, 5: Put #1, , i: P LOF(1): Lock #1, 1: P 0: Unlock #1, 1: P 0: Lock #1: P 0: Unlock #1: P 0: Unlock #1, 3 To 4: P 0: Lock #5: P 0: Close
    Records_More = Finish()
End Function

' ---- More on files and folders
Public Function Folders_More() As String
    Dim x As Variant, i As Long
    On Error Resume Next
    Begin
    Make "f", "x": MkDir place & "f": P 0: MkDir place & "f\g": P 0: MkDir place & "d": MkDir place & "d\e\": P 0: MkDir place & "d\e ": P 0: MkDir place & "a|b": P 0: MkDir place & "a*": P 0: MkDir "Q:\x": P 0: MkDir " ": P 0: RmDir place & "f": P 0: RmDir place & "d": P 0: RmDir place & "d*": P 0: RmDir "Q:\x": P 0: RmDir "C:\": P 0: RmDir place & "a?": P 0: RmDir place & "d\e\": P 0: P Found("*", vbDirectory)
    ChDir place & "d": RmDir place & "d": P 0: ChDir place: RmDir place & "d": P 0: ChDir place & "f": P 0: ChDir "Q:\": P 0: ChDir "*": P 0: ChDir place & "nope": P 0: P CurDir("Q"): P CurDir("QX"): P CurDir("Cx") = CurDir("C"): P CurDir("ä"): P CurDir("*"): ChDrive "Q": P 0: ChDrive "Cx": P 0: ChDrive "ä": P 0: ChDrive "*": P 0
    P FileLen(""): P 0: P FileLen(place & "*"): P 0: P FileLen("Q:\x"): P 0: P FileLen(place & "nope\x"): P 0: P FileLen(place & "f\x"): P 0: P FileLen(place): P 0: P GetAttr(place): P 0: P GetAttr("C:\") And 16: P 0: P GetAttr(place & "nope\x"): P 0: P GetAttr("Q:\x"): P 0: P GetAttr(place & "a|b"): P 0
    P FileDateTime(place & "nope\x"): P 0: P FileDateTime("Q:\x"): P 0: P FileDateTime(""): P 0: P FileDateTime(place & "*"): P 0: SetAttr place & "nope\x", 0: P 0: SetAttr "", 0: P 0: SetAttr place & "*", 0: P 0: SetAttr place & "f", 128: P 0: SetAttr place & "f", 1: P 0: P GetAttr(place & "f"): SetAttr place & "f", 7: P GetAttr(place & "f"): SetAttr place & "f", 32: P GetAttr(place & "f"): SetAttr place & "f", 256: P 0: SetAttr place & "f", -1: P 0: SetAttr place & "f", 0: P GetAttr(place & "f")
    Kill place & "nope\x": P 0: Kill "Q:\x": P 0: Kill place: P 0: Kill place & "a|b": P 0: Kill place & "f\x": P 0: MkDir place & "d": Kill place & "d": P 0: Kill place & "d\*.*": P 0: Make "d\1", "": Make "d\2", "": Kill place & "d\*.*": P 0: P Found("d\*")
    Name place & "f" As place & "F": P 0: P Found("*"): Name place & "f" As place & "f": P 0: Name place & "f" As place & "d": P 0: Name place & "d" As place & "f": P 0: Name place & "d" As place & "d2\x": P 0: Name place & "f" As place & "nope\f": P 0: Name place & "f*" As place & "g": P 0: Name place & "f" As place & "g*": P 0: Name place & "f" As "": P 0: Name "" As place & "f": P 0: ChDir place: Name place & "f" As "g": P 0: P Found("*"): P Len(Dir$("g")): Kill "g"
    Make "f", "x": FileCopy place & "f", place & "F": P 0: FileCopy place & "f", place & "nope\x": P 0: FileCopy place & "f", "": P 0: FileCopy "", place & "f": P 0: FileCopy place & "f*", place & "g": P 0: FileCopy place & "f", place & "g*": P 0: FileCopy place & "d", place & "g": P 0: FileCopy place & "f", place & "d": P 0: FileCopy place & "f", place & "d\": P 0: Make "r", "": SetAttr place & "r", 1: FileCopy place & "f", place & "r": P 0: P Text("r"): FileCopy place & "r", place & "r2": P 0: P GetAttr(place & "r2"): Open place & "f" For Binary As #1: FileCopy place & "f", place & "g": P 0: Name place & "f" As place & "g2": P 0: Close: Open place & "g" For Output As #1: FileCopy place & "f", place & "g": P 0: Close
    SetAttr place & "r", 0: SetAttr place & "r2", 0
    Folders_More = Finish()
End Function
Public Function Fso_More() As String
    Dim o As Object, x As Object, a As Variant
    On Error Resume Next
    Begin
    ChDir place
    Set o = CreateObject("Scripting.FileSystemObject")
    For Each a In Array("C:\a. \b.", "C:\a.", "C:\a ", "C:\a. ", "C:\a .", "C:\. .\b", "C:\...", "C:\a\...\b", "C:\ a", "C:\a \b", "C:\a.\b", "C:\a..\b", "C:\a b. c", "\\srv\share\..\x", "\\srv\share", "\\srv", "\\srv\share\a\..\..\..\b", "C:a", "C:\con.txt", "C:\a\\\\b", "C:\a/../b", "C:")
        P a & "=" & Replace(o.GetAbsolutePathName(a), CurDir$, "<C>")
    Next
    Make "y.txt", "abc": Set x = o.GetFile(place & "y.txt")
    x.Name = "a\b": P 0: P x.Name: x.Name = "a?b": P 0: P x.Name: x.Name = "": P 0: P x.Name: x.Name = "z.txt": P 0: P x.Name: P x.Path: x.Name = "z.txt": P 0: Make "w", "": x.Name = "w": P 0: P x.Name: P Found("*")
    For Each a In Array(0, 1, 2, 4, 7, 8, 16, 32, 64, 128, 1024, 2048, 4096, -1, 65536)
        Err.Clear: x.Attributes = a: P Err.Number & ":" & a & "=" & GetAttr(place & "z.txt") & "/" & x.Attributes
    Next
    x.Attributes = 0: Set x = o.GetFolder(place & "."): P x.Attributes: x.Attributes = 18: P 0: P x.Attributes: x.Attributes = 16: P 0: x.Attributes = 0: P 0: P x.Attributes: P x.Name: P x.ParentFolder.Name <> "": P o.GetFolder("C:\").Name: P o.GetFolder("C:\").Path: P o.GetFolder("C:\").IsRootFolder: P o.GetFolder("C:\").ParentFolder Is Nothing: P x.IsRootFolder: P x.Type <> "": P TypeName(x.Files.Item("z.txt")): P x.Files("nope").Name: P 0: P x.Files.Count: P x.SubFolders.Count: P x.SubFolders("nope").Name: P 0
    Fso_More = Finish()
End Function

' ---- What a statement prints when a piece of it prints itself or fails, and lines with a width
Private Function Printing(ByVal s As String) As String
    Print #1, "<" & s & ">";: Printing = s
End Function
Public Function Print_Order() As String
    Dim z As Long, v As Variant
    On Error Resume Next
    Begin
    Open place & "p" For Output As #1
    Print #1, "a"; Printing("b"); "c": P Printed(1): Print #1, Printing("a"); Printing("b"): P Printed(1): Print #1, "a"; Printing("b"),: Print #1, "c": P Printed(1)
    Print #1, "a"; 1 / z; "c": P 0: P Printed(1): Print #1, "a"; 1 / z; "c": Print #1, "d": P Printed(1): Print #1, "a",: Print #1, "b"; 1 / z: Print #1, "c": P 0: P Printed(1)
    Print #1, "a"; Tab(40000); "c": Print #1, "d": P 0: P Printed(1): Print #1, "a"; v(1); "c": Print #1, "d": P 0: P Printed(1): Print #1, "a"; Array(1); "c": Print #1, "d": P 0: P Printed(1)
    Write #1, "a"; Printing("b"); "c": P Printed(1): Write #1, "a"; 1 / z; "c": Write #1, "d": P 0: P Printed(1)
    Width #1, 13: Print #1, "abcdefghij"; Spc(5); "x": P Printed(1): Width #1, 13: Print #1, "abcdefghij"; Spc(3); "x": P Printed(1): Width #1, 13: Print #1, "abcdefghij"; Spc(16); "x": P Printed(1): Width #1, 13: Print #1, "abcdefghij"; Spc(20); "x": P Printed(1): Width #1, 13: Print #1, "abcdefghij"; Tab(16); "x": P Printed(1)
    Width #1, 13: Print #1, "abcdefghijklm";: Print #1, "n"; Spc(1); "x": P Printed(1): Width #1, 13: Print #1, "abcdefghijklmnopqrst"; "x";: Print #1, "y": P Printed(1): Width #1, 13: Print #1, "abcdef" & vbCrLf & "ghi"; "jklmnopqrst": P Printed(1): Width #1, 13: Print #1, 1234567; 1234567: P Printed(1)
    Width #1, 13: Print #1, "a";: Width #1, 3: Print #1, "bcd"; "e": P Printed(1): Width #1, 5: Write #1, "abcdef": Print #1, "abc";: Print #1, "def": P Printed(1): Width #1, 5: Print #1, "abc";: Print #1, 1;: Print #1, "x";: P Printed(1): Width #1, 5: Print #1, "a" & vbTab & "b" & Chr$(1) & "cde"; "f"; "g": P Printed(1)
    Print #1, "abc";: P Seek(1): P Loc(1): P LOF(1): Width #1, 1: Print #1, "abc"; "d"; 1; Tab(1); "e": P Printed(1): Width #1, 0: P 0: Width #1, 256: P 0: Width #1, 255: P 0: Print #1, String$(250, "x"); "abcdef": P Len(Printed(1))
    Print_Order = Finish()
End Function
Public Function Input_More() As String
    Dim x As Variant
    On Error Resume Next
    Begin
    For Each x In Array("1!,r", "1#,r", "1@,r", "1^,r", "1.5!,r", "1.5#,r", "1.5%,r", "1.5@,r", "-5%,r", "0%,r", "#a,r", "#,r", "#TRUE,r", "#a#,r", "1e5%,r", "1e2#,r", "70000%,r", "1%x,r", "&H1%,r", "&H1&,r", "&Hx,r", "-&H1,r")
        Take x, "VIDBT"
    Next
    For Each x In Array("&H8000,r", "&HFFFF8000,r", "&H80000000,r", "&H7FFFFFFF,r", "&H10000,r", "&O177777,r", "&O200000,r", "&H123456789,r", "&HFFFFFFFF&,r", "&HFFFFFFFF^,r", "&HFFFFFFFFFFFFFFFF^,r", "&H,r", "99999999999&,r", "123456789012345,r", "1234567890123456,r", "9007199254740993,r", "1000000000000000,r", "100000000000000000000,r", "12345678901234567890123456789,r", "79228162514264337593543950335,r", "79228162514264337593543950336,r", "123456789012345678901234567890123,r")
        Take x, "V"
    Next
    For Each x In Array("0.12345678901234567890123456789,r", "0.1234567890123456789012345678901234,r", "1.0,r", "1.00000,r", "0.00001,r", "1.00005,r", "12345678901234.56789,r", "922337203685477.5808,r", "-922337203685477.5808,r", "1e-400,r", "1e-5%,r", "1E5x,r", "1.5@x,r", "1.23456@,r", "1d400,r", "99999999999^,r", "9223372036854775807^,r", "9223372036854775808^,r", "1e40!,r", "000012,r", "0000000000000000000000000000001.5,r", "1.500000000000000000000000000000000,r")
        Take x, "V"
    Next
    Input_More = Finish()
End Function

' ---- Dates as English writes them: what stands between two # is read so in every region
Private Sub English(ByVal list As String)
    Dim x As Variant, v As Variant, n As Long
    On Error Resume Next
    For Each x In Split(list, ";")
        Make "e", "#" & x & "#": Open place & "e" For Input As #1: v = "?": Err.Clear: Input #1, v: n = Err.Number: Close #1
        If VarType(v) <> vbDate Then
            P x & "=" & IIf(n, "E" & n, v)
        ElseIf Year(v) = Year(Date) Then
            P x & "=y " & Format$(v, "mm\-dd hh\:nn\:ss")
        Else
            P x & "=" & Format$(v, "yyyy\-mm\-dd hh\:nn\:ss")
        End If
    Next
End Sub
Public Function Dates_English() As String
    On Error Resume Next
    Begin
    English "1/2/2000;1-2-2000;1.2.2000;1/2;1-2;1.2;1.13;13.1;13/2/2000;2/13/2000;13/2;13-2;2000/1/2;2000-1-2;2000.1.2;2000/13/1;2000/1/13;2000/30/1;2000/1;2000-1;1/2000;13/2000;1 2 2000;1 2;13 1;2000 1 2;1 2000;Jan 2 2000;January 2 2000;2 Jan 2000;2 January;Jan 2;Jan 2000;Jan-2-2000;2-Jan-2000;2-Jan-00;2Jan2000;Jan2;Jan 2/2000;Jan/2/2000;2/Jan/2000"
    English "1/2/00;1/2/29;1/2/30;1/2/49;1/2/50;1/2/99;1/2/100;1/2/1;1/2/0;1/2/01;1/2/001;1/2/0001;1/2/2000 3:04;1/2/2000 3:04:05;1/2/2000 3:04 PM;1/2/2000 3PM;3:04 1/2/2000;3:04 PM 1/2/2000;3 PM 1/2/2000;3:04;3:04:05;3:04 AM;3 AM;3AM;3a;3 p;3 am;3 Pm;15:04;15:04 PM;15:04 AM;15 PM;0 AM;0 PM;12 AM;12 PM;12:00 AM;12:00 PM;24:00;23:59:59;0:00;3:60;3:04:60;3.04;3.04.05;3.04 PM;1.2.3 PM"
    English "Sun 1/2/2000;Sunday January 2 2000;Mon January 2 2000;Sunday;2. Jan 2000;2nd Jan 2000;2/29/2000;2/29/1999;2/29;2/30;13/13/2000;0/1/2000;1/0/2000;1/32/2000;32/1/2000;1/32;32/1;12/31;31/12;12/31/9999;1/1/100;1/1/0100;1/1/99;1/1/10000;Jan 1;Jan 32;Jan 45;32 Jan;32 Jan 5;Jan 5 32;5 32 Jan;Feb 29;Feb 30;Mar 2000 5;2000 Jan 5;May 5 5;Sept 5 2000;Sep 5 2000;Septem 5 2000;Januar 5 2000;Mai 5 2000;Ja 5 2000;jan 5 2000;JANUARY 5 2000"
    English " 1/2/2000;1/2/2000 ;1 / 2 / 2000;1/2/2000 3:04:05.5;1/2/2000 3:4:5;1/2 3:04;3:04 Jan 2;1-Jan-2000 3:04:05 pm;1/2/2000 25:00;1/2/2000 3:61;1/2/2000 3;1/2/2000 3 4;1;45000;0;1.5;-1;1:2:3:4;1//2;1/-2;-1/2/2000;1/2-2000;1-2/2000;1.2/2000;1/2.2000;a;PM;3:04 P;3:04 A M;3:04 a.m.;3:04PM;3:04:05PM;T3:04;2000-01-02T03:04:05;20000102;1/2/2000 AM;AM 3:04;PM 3;3::04;3:;:3;1/;/1;1/2/;1/2/2000/;1/2/2000 1/2/2000;Jan;Jan Feb;1 Jan Feb;Jan 1 Feb;1/2/2000 Jan;1:2 3:4"
    Dates_English = Finish()
End Function

' ---- Names, one kind of pattern after the other
Private Sub Several()
    Dim x As Variant
    For Each x In Array("a.b.c", "abc", "a", "abc.d", "abc.def", "abcdefghi.jkl", ".x", "a b.txt", "ABCD", "a.txt.bak", "ab", "x.y", "e.")
        Make x, ""
    Next
    MkDir place & "dir": MkDir place & "dir.x"
End Sub
Public Function Names_Plain() As String
    Dim x As Variant
    On Error Resume Next
    Begin
    Several
    For Each x In Array("*", "*.*", "*.", "?", "??", "???", "????", "a*", "a?", "*c", "*.?", "*.??", "*.???", "?.*", "???.*", "*.*.*", "*b*", "a.*.c", "a.b.?", "*.b*", "**", "*?", "?*", "?.", "??.", ".*", "*..", "a.", "abc.", "x", "x.", "[a]", "a#", "abcdefg*", "*jkl", "a b*", "* *", "?.?", "a?.?", "a??.*", "*.t*k", "*.*k", "a.t*", "?????.*", "*.?.*", "*.b.c", "*b.c", "a*.", "a*c.*", "*a*.*", "?.y")
        P x & "=" & Found(x)
    Next
    P Found("*", vbDirectory): P Found("*.", vbDirectory): P Found("d*", vbDirectory): P Found("*.x", vbDirectory): P Found("?", vbDirectory): P Found("??", vbDirectory): P Found("*.*", vbDirectory): P Found("???", vbDirectory): P Found(".*", vbDirectory): P Found(".", vbDirectory)
    Names_Plain = Finish()
End Function
Public Function Names_Kinds() As String
    Dim x As Variant
    On Error Resume Next
    Begin
    For Each x In Array(0, 1, 2, 3, 4, 6, 7, 32, 33, 34, 39): Make "f" & x, "": SetAttr place & "f" & x, x: Next
    MkDir place & "d": MkDir place & "h": SetAttr place & "h", 2: P GetAttr(place & "h"): MkDir place & "s": SetAttr place & "s", 6: P GetAttr(place & "s")
    For Each x In Array(0, 1, 2, 4, 6, 7, 16, 18, 20, 22, 23, 32, 34, 48, 64, 128, 256, 55, 39)
        P x & "=" & Found("*", x)
    Next
    For Each x In Array(0, 1, 2, 3, 4, 6, 7, 32, 33, 34, 39): SetAttr place & "f" & x, 0: Next
    SetAttr place & "h", 0: SetAttr place & "s", 0
    Names_Kinds = Finish()
End Function
Public Function Names_Odd() As String
    On Error Resume Next
    Begin
    Several
    P Dir$(place): P Dir$(Left$(place, Len(place) - 1)): P Dir$(Left$(place, Len(place) - 1), vbDirectory): P Dir$("Q:\*"): P Dir$("Q:\x"): P Dir$(" "): P Dir$(place & "nope\*"): P Dir$(place & "a|b"): P 0: P Dir$(place & "a:b"): P 0: P Dir$(place & "a\*"): P 0: P Dir$(place & "a\"): P 0: P Dir$(place & "*\a"): P 0: P Dir$(place & "dir\"): P Dir$(place & "dir"): P Dir$(place & "dir", vbDirectory): P Dir$(place & "dir\", vbDirectory)
    P Dir$(place & "x*"): P Dir$: P Dir$: P 0: P Dir$(place & "abc"): P Dir$: P 0: P Dir$: P 0: P Dir$(place & "nope"): P 0: P Dir$: P 0
    Names_Odd = Finish()
End Function
Public Function Names_Signs() As String
    Dim x As Variant
    On Error Resume Next
    Begin
    Several
    For Each x In Array("<", "<.", "a<", "<c", ">", ">>>", "a>", "a""b", "abc""", """x", "<.b", "<""b", "<""*")
        P x & "=" & Found(x)
    Next
    Names_Signs = Finish()
End Function
Public Function Names_Short() As String
    Dim x As Variant
    On Error Resume Next
    Begin
    For Each x In Array("liste.xls", "mappe.xlsx", "zeile.xlsm", "seite.html", "lange tabelle.xls", "x.y.xlsx", ".hidden", "readme", "longreadme", "a.b", "neunstell.xls", "k.jpeg")
        Make x, ""
    Next
    For Each x In Array("*.xls", "*.htm", "m*.xls", "mappe.xls", "MAPPE~1.XLS", "*.xls?", "*.xl", "lange*.xls", "longre~1", "*.xls*", "?????.xls", "??????????.xls", "*.x", "*.", "*.???", "*.????", "*.jpg", "*.jpe", "n*.xls", "*~1.xls", "k~1.jpe", "seite.htm", "*.xlsx", "*.xlsxx", "*l.xls", "?*.xls")
        P x & "=" & Found(x)
    Next
    Kill place & "*.htm": P 0: P Found("*")
    Names_Short = Finish()
End Function
Public Function Folders_Odd() As String
    Dim v As Variant
    On Error Resume Next
    Begin
    Make "f", "x"
    P FileLen(place & "a|b"): P 0: P FileLen(" "): P 0: P FileLen(place & "f."): P 0: P FileLen(place & "a:b"): P 0: P GetAttr(place & "*"): P 0: P GetAttr(""): P 0: P GetAttr(" "): P 0: P GetAttr(place & "f\x"): P 0: P GetAttr(place & "f\"): P 0: P GetAttr(place & "nope"): P 0: P FileDateTime(place & "a|b"): P 0: P FileDateTime(place & "f\x"): P 0: P FileDateTime(place): P 0
    SetAttr place & "a|b", 0: P 0: SetAttr place & "f\x", 0: P 0: SetAttr " ", 0: P 0: SetAttr place & "f\", 0: P 0: Name place & "a|b" As place & "x": P 0: Name place & "f" As place & "a|b": P 0: Name place & "f" As " ": P 0: Name place & "f\x" As place & "x": P 0: Name place & "nope" As place & "nope\x": P 0
    FileCopy place & "a|b", place & "x": P 0: FileCopy place & "f", place & "a|b": P 0: FileCopy place & "nope", place & "x": P 0: FileCopy place & "nope\x", place & "x": P 0: FileCopy " ", place & "x": P 0: FileCopy place & "f\x", place & "x": P 0: FileCopy place & "f", place & "f\x": P 0
    Open place & "a|b" For Input As #1: P 0: Open place & "a<b" For Output As #1: P 0: Open place & "f\x" For Input As #1: P 0: Open place & "f\x" For Output As #1: P 0: Open place & "nope\x" For Output As #1: P 0: Open place & "nope\x" For Input As #1: P 0: Open place & "f\" For Input As #1: P 0: Open place & "nope" For Binary Access Read As #1: P 0: Open place & "nope\x" For Binary As #1: P 0: Close
    MkDir place & "f\x\y": P 0: MkDir place & "nope\y": P 0: ChDir place & "f\x": P 0: RmDir place & "f\x": P 0: RmDir place & "nope\x": P 0: Kill place & "f\*": P 0: Kill place & "*|": P 0: MkDir place & "a:b": P 0: MkDir "": P 0
    P FileLen(place & "f"): Open place & "f" For Append As #1: Print #1, "abc": P FileLen(place & "f"): P LOF(1): Close: P FileLen(place & "f"): Open place & "f" For Binary As #1: Put #1, 10, 5: P FileLen(place & "f"): P LOF(1): Close: P FileLen(place & "f"): Open place & "f" For Input As #1: P FileLen(place & "f"): Close
    Folders_Odd = Finish()
End Function
Public Function Locks_All() As String
    Dim b As Byte
    On Error Resume Next
    Begin
    Make "a", "0123456789abcdefghij"
    Open place & "a" For Binary Shared As #1: Open place & "a" For Binary Shared As #2: b = 65
    Lock #1, 3 To 5: P 0: Put #2, 3, b: P 0: Put #2, 6, b: P 0: Get #2, 5, b: P 0: P b: Get #2, 2, b: P 0: P b: Put #1, 4, b: P 0: Get #1, 5, b: P 0: P b: Lock #2, 5 To 6: P 0: Lock #1, 5 To 6: P 0: Lock #2, 6: P 0: Unlock #2, 6: P 0: Unlock #1, 3 To 4: P 0: Unlock #1: P 0: Unlock #1, 3 To 5: P 0: Unlock #1, 3 To 5: P 0
    Lock #1: P 0: Put #2, 3, b: P 0: Put #2, 100, b: P 0: Unlock #1: P 0: Lock #1, 3: P 0: Put #2, 3, b: P 0: Put #2, 4, b: P 0: Unlock #1, 3: P 0: Lock #1, 5 To 3: P 0: Lock #1, 0: P 0: Lock #1, -1: P 0: Lock #1, 1 To 2: Close #1: Put #2, 1, b: P 0: Close
    Open place & "a" For Random Shared As #1 Len = 4: Open place & "a" For Random Shared As #2 Len = 4: Lock #1, 2 To 3: P 0: Put #2, 1, b: P 0: Put #2, 2, b: P 0: Get #2, 3, b: P 0: Put #2, 4, b: P 0: Unlock #1, 2 To 3: P 0: Close
    Open place & "a" For Input Shared As #1: Lock #1: P 0: Unlock #1: P 0: Lock #1, 5: P 0: Unlock #1, 7: P 0: Close: Open place & "a" For Output As #1: Lock #1: P 0: Print #1, "x": P 0: Unlock #1: P 0: Close
    Open place & "a" For Input Lock Write As #1: Open place & "a" For Input As #2: P 0: Close: Open place & "a" For Input Lock Read As #1: Open place & "a" For Input As #2: P 0: Close: Open place & "a" For Binary Access Read As #1: Open place & "a" For Binary Access Read Lock Write As #2: P 0: Open place & "a" For Binary Access Write As #3: P 0: Open place & "a" For Binary Access Read As #4: P 0: Close: Open place & "a" For Binary Access Write As #1: Open place & "a" For Binary Lock Write As #2: P 0: Close
    Locks_All = Finish()
End Function

' ---- ADODB.Stream with files
Public Function Stream_Files() As String
    Dim t As Object, b() As Byte
    On Error Resume Next
    Begin
    Set t = CreateObject("ADODB.Stream"): t.charset = "utf-8": t.Open: t.WriteText "aä": t.SaveToFile place & "a": P 0: P t.Position: t.SaveToFile place & "a": P 0: t.SaveToFile place & "a", 2: P 0: t.SaveToFile place & "a", 1: P 0: t.SaveToFile place & "zz\a": P 0: t.Close: P Hexed("a")
    t.Open: t.LoadFromFile place & "a": P t.Position: P t.Size: P t.ReadText: t.LoadFromFile place & "nope": P 0: P t.Size: t.Close: t.LoadFromFile place & "a": P 0
    Set t = CreateObject("ADODB.Stream"): t.Type = 1: t.Open: t.LoadFromFile place & "a": b = t.Read: P UBound(b): P b(0): t.Close: Make "b", "aäb": Set t = CreateObject("ADODB.Stream"): t.Open: t.charset = "iso-8859-1": t.LoadFromFile place & "b": P t.ReadText: P t.charset: t.Close
    Stream_Files = Finish()
End Function
