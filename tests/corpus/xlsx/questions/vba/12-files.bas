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
    Make "a", "one" & vbCrLf & "two" & vbLf & "three" & vbCr & "four" & vbCrLf & vbCrLf & " six " & vbCrLf & "ä" & Chr$(0) & "x" & Chr$(26) & "after" & vbCrLf & "last"
    Open place & "a" For Input As #1
    Do Until EOF(1): Line Input #1, s: P s: If Err.Number Then Exit Do
    Loop
    P Loc(1): P Seek(1): P LOF(1): Line Input #1, s: P s: Seek #1, 5: Line Input #1, v: P v: P EOF(1)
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
    P Found("*"): P Found("*.*"): P Found("*.txt"): P Found("*.TXT"): P Found("?.txt"): P Found("*."): P Found("*", vbDirectory): P Found("*", vbHidden): P Found("*", vbHidden Or vbDirectory): P Found("a.txt"): P Found("A.TXT"): P Found("nope"): P Found("nope\x"): P Found("sub"): P Found("sub", vbDirectory): P Found("sub\", vbDirectory): P Found("", vbDirectory): P Found(""): P Found("*.t*"): P Found("*a*"): P Found("*.tar.gz"): P Found("*.gz"): P Found("?"): P Found("??????"): P Found("*", vbReadOnly): P Found("*", vbVolume): P Found("read.txt"): P Found("hidden.txt"): P Found("<>"): P Found("*.txt|"): P Found("a.*"): P Found(".")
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
