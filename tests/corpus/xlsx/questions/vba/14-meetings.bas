' Where types meet in statements: loops over Variants, Select Case, comparisons of values that are nearly the same, texts read as
' numbers and dates, bytes and texts, what Err says.
'== Questions
Option Explicit
Private Type Fixed1
    s As String * 4
    n As Integer
End Type
Private Type Pair1
    v As Variant
    l As Long
End Type
Private held As Variant
Private heldLong As Long
Private Function Num(ByVal s As String) As Variant
    On Error Resume Next
    Num = CDbl(s)
    If Err.Number <> 0 Then Num = CVErr(Err.Number)
End Function
Private Function Dat(ByVal s As String) As Variant
    On Error Resume Next
    Dat = CDate(s)
    If Err.Number <> 0 Then Dat = CVErr(Err.Number)
End Function
Private Function Kinds() As Variant
    Kinds = Array(True, CByte(1), 1, 1&, 1^, 1!, 1#, 1@, CDec(1), #12/31/1899#, "1", Empty, Null, Nothing, CVErr(2007))
End Function
Private Function Letter(ByVal v As Variant) As String
    If IsObject(v) Then
        Letter = "O"
    Else
        Letter = Split("Empty Null I L S D C T $ O E B V N 14 Y 18 19 LL")(VarType(v) + IIf(VarType(v) = 17, -2, IIf(VarType(v) = 20, -2, IIf(VarType(v) = 14, -1, 0))))
    End If
End Function

' ---- For with a Variant: which type its variable has, by the types of where it begins, ends and how it goes on
Private Function Began(ByVal a As Variant, ByVal b As Variant, Optional ByVal c As Variant) As String
    Dim v As Variant
    On Error Resume Next
    v = "none"
    If IsMissing(c) Then
        For v = a To b
            Exit For
        Next
    Else
        For v = a To b Step c
            Exit For
        Next
    End If
    If Err.Number <> 0 Then Began = "E" & Err.Number Else Began = Letter(v)
End Function
Private Function Ended(ByVal a As Variant, ByVal b As Variant, ByVal c As Variant) As String
    Dim v As Variant, n As Long
    On Error Resume Next
    For v = a To b Step c
        n = n + 1
        If n > 9 Then Exit For
    Next
    If Err.Number <> 0 Then Ended = "E" & Err.Number & "/" & n Else Ended = Letter(v) & CStr(v) & "/" & n
End Function
Public Function For_Types() As String
    Dim a As Variant, b As Variant, s As String
    For Each a In Kinds()
        s = s & Letter(a) & ":"
        For Each b In Kinds()
            s = s & " " & Began(a, b)
        Next
        s = s & vbLf
    Next
    For_Types = s
End Function
Public Function For_StepTypes() As String
    Dim a As Variant, b As Variant, c As Variant, s As String
    For Each a In Array(1, 1&, 1!, 1#, 1@, "1")
        For Each b In Array(1, 1&, 1!, 1#, 1@, "1")
            s = s & Letter(a) & Letter(b) & ":"
            For Each c In Kinds()
                s = s & " " & Began(a, b, c)
            Next
            s = s & vbLf
        Next
    Next
    For_StepTypes = s
End Function
Public Function For_Ends() As String
    Dim a As Variant, s As String
    For Each a In Kinds()
        s = s & Letter(a) & ": " & Ended(a, 3, 1) & " | " & Ended(1, a, 1) & " | " & Ended(1, 3, a) & " | " & Ended(a, 1, -1) & vbLf
    Next
    s = s & Ended(CByte(250), CByte(255), 1) & " | " & Ended(CByte(250), CByte(255), CByte(1)) & " | " & Ended(CByte(2), CByte(0), CByte(1)) & " | " & Ended(32760, 32767, 1) & " | " & Ended(2147483640, 2147483647, 1) & " | " & Ended(9223372036854775800^, 9223372036854775807^, 1) & vbLf
    s = s & Ended("1", "3", "1") & " | " & Ended("1", "10", 1) & " | " & Ended("a", "c", 1) & " | " & Ended("1,5", 3, 1) & " | " & Ended(1, "3,5", 1) & " | " & Ended(1.5, 3, 1) & " | " & Ended(1.5, 3, "0,5") & vbLf
    s = s & Ended(CDec("1,5"), 3, 1) & " | " & Ended(1, CDec("3,5"), 1) & " | " & Ended(1.5@, 3, 1) & " | " & Ended(1, 3, CDec("0,5")) & " | " & Ended(1, 3, 0.5@) & " | " & Ended(1.5!, 3, 0.1!) & vbLf
    s = s & Ended(True, False, 1) & " | " & Ended(False, True, -1) & " | " & Ended(True, True, True) & " | " & Ended(1, 3, 1.5) & " | " & Ended(1, 3, 0.1!) & " | " & Ended(1, 1, 0.5) & " | " & Ended(1&, 3&, 1&) & " | " & Ended(1&, 3, 2) & vbLf
    s = s & Ended(#1/1/2000#, #1/3/2000#, 1) & " | " & Ended(#1/1/2000#, 36528, 1) & " | " & Ended(36526, #1/3/2000#, 1) & " | " & Ended(#1/1/2000#, #1/2/2000#, 0.5) & " | " & Ended(#12/31/9999#, 2958467, 1)
    For_Ends = s
End Function
Public Function For_Declared2() As String
    Dim i As Integer, l As Long, y As Byte, c As Currency, d As Double, s As Single, t As Date, q As LongLong, n As Long
    On Error Resume Next
    n = 0: For i = 1.5 To 3.5: n = n + 1: Next: P i: P n
    n = 0: For i = 1 To 3 Step 0.5: n = n + 1: If n > 9 Then Exit For
    Next: P i: P n
    n = 0: For l = 1 To 3 Step 1.5: n = n + 1: Next: P l: P n
    n = 0: For l = 1 To 2.5: n = n + 1: Next: P l: P n
    n = 0: For y = 250 To 255: n = n + 1: Next: P y: P n
    Err.Clear: n = 0: For y = 5 To 1 Step -1: n = n + 1: Next: P y: P n
    Err.Clear: n = 0: For i = 32766 To 32767: n = n + 1: Next: P i: P n
    Err.Clear: n = 0: For c = 1 To 2 Step 0.33333: n = n + 1: Next: P c: P n
    n = 0: For s = 0 To 1 Step 0.1: n = n + 1: Next: P s: P n
    n = 0: For d = 0 To 1 Step 0.1: n = n + 1: Next: P d: P n
    n = 0: For t = #1/1/2000# To #1/3/2000# Step 0.5: n = n + 1: Next: P t: P n
    n = 0: For q = 9223372036854775806^ To 9223372036854775807^: n = n + 1: Next: P q: P n
    Err.Clear: n = 0: For i = 1 To 40000: n = n + 1: Next: P i: P n
    Err.Clear: n = 0: For l = "1" To "3": n = n + 1: Next: P l: P n
    n = 0: For i = #1/1/1900# To #1/3/1900#: n = n + 1: Next: P i: P n
    n = 0: For y = 1 To 3: n = n + 1: y = y + 1: Next: P y: P n
    l = 3: n = 0: For i = 1 To l: l = 5: n = n + 1: Next: P i: P n
    For_Declared2 = Done()
End Function

' ---- Select Case of declared types: what a test is converted to
Private Function Cased(ByVal v As Variant, ByVal how As Long) As String
    Dim i As Integer, l As Long, y As Byte, c As Currency, d As Double, s As Single, t As Date, b As Boolean, z As String, q As LongLong
    On Error Resume Next
    i = 2: l = 2: y = 2: c = 2: d = 2: s = 2: t = 2: b = True: z = "2": q = 2
    Select Case how
        Case 0: Select Case i: Case v: Cased = "1": Case Else: Cased = "0": End Select
        Case 1: Select Case l: Case v: Cased = "1": Case Else: Cased = "0": End Select
        Case 2: Select Case y: Case v: Cased = "1": Case Else: Cased = "0": End Select
        Case 3: Select Case c: Case v: Cased = "1": Case Else: Cased = "0": End Select
        Case 4: Select Case d: Case v: Cased = "1": Case Else: Cased = "0": End Select
        Case 5: Select Case s: Case v: Cased = "1": Case Else: Cased = "0": End Select
        Case 6: Select Case t: Case v: Cased = "1": Case Else: Cased = "0": End Select
        Case 7: Select Case b: Case v: Cased = "1": Case Else: Cased = "0": End Select
        Case 8: Select Case z: Case v: Cased = "1": Case Else: Cased = "0": End Select
        Case 9: Select Case q: Case v: Cased = "1": Case Else: Cased = "0": End Select
    End Select
    If Err.Number <> 0 Then Cased = Cased & "E" & Err.Number
End Function
Public Function Case_Variants() As String
    Dim v As Variant, how As Long, s As String
    For Each v In Array(2, 2.4, 2.5, 1.5, 2!, 2@, CDec(2), "2", "2,0", "2,4", " 2", "abc", True, #1/1/1900#, #1/1/1900 6:00:00 AM#, 40000, 3000000000#, 1E+300, Empty, Null, Nothing, CVErr(2007), Array(2))
        s = s & Letter2(v) & ":"
        For how = 0 To 9
            s = s & " " & Cased(v, how)
        Next
        s = s & vbLf
    Next
    Case_Variants = s
End Function
Private Function Letter2(ByVal v As Variant) As String
    On Error Resume Next
    Letter2 = TypeName(v)
    Letter2 = TypeName(v) & " " & CStr(v)
End Function
Public Function Case_Literals() As String
    Dim i As Integer, l As Long, y As Byte, c As Currency, d As Double, s As Single, t As Date, b As Boolean, z As String, q As LongLong, v As Variant
    On Error Resume Next
    i = 2: l = 2: y = 2: c = 2: d = 2.5: s = 2.5: t = 2: b = True: z = "2": q = 2: v = 2
    Select Case i: Case 2.4: P 1: Case Else: P 0: End Select
    Select Case i: Case 2.5: P 1: Case Else: P 0: End Select
    Select Case i: Case 1.5: P 1: Case Else: P 0: End Select
    Select Case i: Case 40000: P 1: Case Else: P 0: End Select
    Select Case i: Case "2": P 1: Case Else: P 0: End Select
    Select Case i: Case "2,4": P 1: Case Else: P 0: End Select
    Select Case i: Case "abc": P 1: Case Else: P 0: End Select
    Select Case i: Case True: P 1: Case Else: P 0: End Select
    Select Case i: Case Is > 1.6: P 1: Case Else: P 0: End Select
    Select Case i: Case Is < 2.4: P 1: Case Else: P 0: End Select
    Select Case i: Case 1.6 To 1.9: P 1: Case Else: P 0: End Select
    Select Case i: Case 2.1 To 2.4: P 1: Case Else: P 0: End Select
    Select Case y: Case 2.4: P 1: Case Else: P 0: End Select
    Select Case y: Case 300: P 1: Case Else: P 0: End Select
    Select Case y: Case -1: P 1: Case Else: P 0: End Select
    Select Case l: Case 2.4: P 1: Case Else: P 0: End Select
    Select Case l: Case 3000000000#: P 1: Case Else: P 0: End Select
    Select Case l: Case Is < 3000000000#: P 1: Case Else: P 0: End Select
    Select Case q: Case 2.4: P 1: Case Else: P 0: End Select
    Select Case c: Case 2.00001: P 1: Case Else: P 0: End Select
    Select Case c: Case 1E+20: P 1: Case Else: P 0: End Select
    Select Case d: Case 2.5!: P 1: Case Else: P 0: End Select
    Select Case d: Case "2,5": P 1: Case Else: P 0: End Select
    d = 0.1: s = 0.1
    Select Case d: Case 0.1!: P 1: Case Else: P 0: End Select
    Select Case s: Case 0.1: P 1: Case Else: P 0: End Select
    Select Case s: Case 1E+300: P 1: Case Else: P 0: End Select
    Select Case t: Case 2: P 1: Case Else: P 0: End Select
    Select Case t: Case "01.01.1900": P 1: Case Else: P 0: End Select
    Select Case b: Case 5: P 1: Case Else: P 0: End Select
    Select Case b: Case -1: P 1: Case Else: P 0: End Select
    Select Case b: Case "Wahr": P 1: Case Else: P 0: End Select
    Select Case b: Case "abc": P 1: Case Else: P 0: End Select
    Select Case z: Case 2: P 1: Case Else: P 0: End Select
    Select Case z: Case 2#: P 1: Case Else: P 0: End Select
    Select Case z: Case 1 To 3: P 1: Case Else: P 0: End Select
    Select Case z: Case 10 To 3: P 1: Case Else: P 0: End Select
    Select Case v: Case 2.4: P 1: Case Else: P 0: End Select
    Select Case v: Case "2": P 1: Case Else: P 0: End Select
    Select Case v: Case "10": P 1: Case Else: P 0: End Select
    Select Case v: Case Is < "10": P 1: Case Else: P 0: End Select
    v = "2"
    Select Case v: Case 2: P 1: Case Else: P 0: End Select
    Select Case v: Case "2": P 1: Case Else: P 0: End Select
    Select Case v: Case Is < 10: P 1: Case Else: P 0: End Select
    Select Case v: Case 1 To 10: P 1: Case Else: P 0: End Select
    Select Case i + 0: Case 2.4: P 1: Case Else: P 0: End Select
    Select Case i * 1.5: Case 3: P 1: Case Else: P 0: End Select
    Select Case (i): Case 2.4: P 1: Case Else: P 0: End Select
    Select Case 2: Case 2.4: P 1: Case Else: P 0: End Select
    Select Case 2: Case i: P 1: Case Else: P 0: End Select
    Select Case CByte(5): Case 300: P 1: Case Else: P 0: End Select
    Select Case i = 2: Case 1: P 1: Case Else: P 0: End Select
    Select Case i = 2: Case True: P 1: Case Else: P 0: End Select
    Case_Literals = Done()
End Function

' ---- Values that are nearly the same: = < > between two Variants, a declared one and a Variant, a Variant and a declared one
Private Function Near(ByVal a As Variant, ByVal b As Variant) As String
    On Error Resume Next
    Near = "E"
    Near = IIf(a = b, "=", "") & IIf(a < b, "<", "") & IIf(a > b, ">", "")
    If Err.Number <> 0 Then Near = "E" & Err.Number
End Function
Private Function NearD(ByVal a As Variant, ByVal b As Variant) As String
    Dim i As Integer, l As Long, y As Byte, c As Currency, d As Double, s As Single, t As Date, x As Boolean, z As String, q As LongLong
    On Error Resume Next
    Select Case VarType(a)
        Case vbInteger: i = a: NearD = IIf(i = b, "=", "") & IIf(i < b, "<", "") & IIf(i > b, ">", "")
        Case vbLong: l = a: NearD = IIf(l = b, "=", "") & IIf(l < b, "<", "") & IIf(l > b, ">", "")
        Case vbByte: y = a: NearD = IIf(y = b, "=", "") & IIf(y < b, "<", "") & IIf(y > b, ">", "")
        Case vbCurrency: c = a: NearD = IIf(c = b, "=", "") & IIf(c < b, "<", "") & IIf(c > b, ">", "")
        Case vbDouble: d = a: NearD = IIf(d = b, "=", "") & IIf(d < b, "<", "") & IIf(d > b, ">", "")
        Case vbSingle: s = a: NearD = IIf(s = b, "=", "") & IIf(s < b, "<", "") & IIf(s > b, ">", "")
        Case vbDate: t = a: NearD = IIf(t = b, "=", "") & IIf(t < b, "<", "") & IIf(t > b, ">", "")
        Case vbBoolean: x = a: NearD = IIf(x = b, "=", "") & IIf(x < b, "<", "") & IIf(x > b, ">", "")
        Case vbString: z = a: NearD = IIf(z = b, "=", "") & IIf(z < b, "<", "") & IIf(z > b, ">", "")
        Case vbLongLong: q = a: NearD = IIf(q = b, "=", "") & IIf(q < b, "<", "") & IIf(q > b, ">", "")
        Case Else: NearD = "-"
    End Select
    If Err.Number <> 0 Then NearD = "E" & Err.Number
End Function
Private Function Table(ByVal a As Variant) As String
    Dim x As Variant, y As Variant, s As String
    For Each x In a
        s = s & Letter(x) & ":"
        For Each y In a
            s = s & " " & Near(x, y) & NearD(x, y)
        Next
        s = s & vbLf
    Next
    Table = s
End Function
Public Function Near_Tenth() As String
    Near_Tenth = Table(Array(0.1!, 0.1#, 0.1@, CDec("0,1"), CDate(0.1), "0,1", 0, True))
End Function
Public Function Near_Small() As String
    Near_Small = Table(Array(1.2345!, 1.23451, 1.2345@, CDec("1,23451"), CDate(1.23451), "1,23451", 1))
End Function
Public Function Near_Date() As String
    Near_Date = Table(Array(36527.5!, 36527.50001, 36527.5@, CDec("36527,50001"), CDate(36527.50001), "36527,50001", 36527&, 36527^))
End Function
Public Function Near_Large() As String
    Near_Large = Table(Array(1.677722E+07!, 16777217&, 16777217^, 16777217#, 16777217@, CDec(16777217)))
End Function
Public Function Near_Larger() As String
    Near_Larger = Table(Array(9007199254740993^, 9007199254740992#, CDec("9007199254740993"), CDec("9007199254740992,5"), 922337203685477.5807@, 922337203685477.5#, 922337203685478^, "9007199254740993"))
End Function
Public Function Near_Largest() As String
    Near_Largest = Table(Array(9223372036854775807^, 9.2233720368547758E+18, CDec("9223372036854775807"), CDec("79228162514264337593543950335"), 7.9228162514264338E+28, 1E+300, 3E+38!))
End Function
Public Function Near_Text() As String
    Dim a As Variant, z As Variant, s As String
    For Each a In Array(1, 1&, 1.2345@, 1.23451, 0.1!, CByte(44), 1^, True, False, CDate(36527), CDate(36527.5))
        s = s & Letter(a) & CStr(a) & ":"
        For Each z In Array("1", " 1 ", "1,4", "0,6", "1,2345", "1,23451", "1,23454", "0,1", "300", "44", "&H1", "1E0", "1 " & ChrW(8364), "Wahr", "True", "False", "Falsch", "0", "02.01.2000", "02.01.2000 12:00", "12:00", "36527", "36527,5", "2.1.2000", "1e400", "(1)", "", "x", "1%", "-1")
            s = s & " " & NearD(a, z)
        Next
        s = s & vbLf
    Next
    Near_Text = s
End Function
Public Function Near_Compare() As String
    Dim o As New Texts1
    Near_Compare = o.All()
End Function
Public Function Text_Numbers() As String
    Dim s As Variant
    For Each s In Array("1e4999", "1e5000", "1e9999", "1e10000", "1e32767", "1e32768", "1e65536", "1e99999", _
        "1e100000", "1e999999", "1e9999999999", "1e99999999999999999999", "1e-9999", "1e-10000", "1e-32768", "1e-32769", _
        "1e-65536", "1e-99999", "1e-100000", "1e-9999999999", "1e-99999999999999999999", "1e000001", "1e-000001", "1e0000000000000000000001", _
        "0e99999", "0e999999999999", "+5" & ChrW(8364), "(5" & ChrW(8364) & ")", "(" & ChrW(8364) & "5)", ChrW(8364) & "(5)", "1e5-", "5-" & ChrW(8364), _
        "5+", "(5", "5" & ChrW(8364) & ChrW(8364), ChrW(8364), "5 " & ChrW(8364) & " ", "1.000 " & ChrW(8364), ChrW(8364) & ChrW(8364) & "5", "5" & ChrW(8364) & "-", _
        "5" & ChrW(8364) & "+", "-5" & ChrW(8364), ChrW(8364) & "-5", ChrW(8364) & "+5", "(5)-", "-(5)", "+(5)", "(-5)", _
        "(+5)", "((5))", "( 5 )", "5 -", "- 5", "-" & ChrW(8364) & "5", "5- " & ChrW(8364), "5 " & ChrW(8364) & "-", _
        "(5)" & ChrW(8364), "1e5" & ChrW(8364), ChrW(8364) & "1e5", "1" & ChrW(8364) & "5", "1,5" & ChrW(8364), "1.5" & ChrW(8364), "5 1", "1 000", _
        "1'000", "1,", "1.", "1,,5", ",5", ".5", "-,5", "1,5,5", _
        "1.2,3.4", "1.234,5", "1.2.3,4", "0x10", "5%", "5$", "$5", "5D2", _
        "5d+2", "5e", "5e+", "5e 2", "5 e2", "e5", "&HFF", "&hff", _
        " &HFF", "&HFF ", "&HFF&", "&HFFFF%", "&O17", "&17", "-&HFF", "&H", _
        "&HG", "1#", "1!", "1@", "1&", "1%", "1^", "½", _
        ChrW(1635), ChrW(65301), "1" & ChrW(9), ChrW(10) & "1", "1" & ChrW(10), "1 000", ChrW(8722) & "5", "+-5", _
        "--5", "5 EUR", "5 DM", "1/2", "1:30", "1E5.5", "1E5,5", "inf", _
        "nan", "Infinity", "1_000", "1e+5", "1e+-5", "1E05", "00012", "0,", _
        "-0", "+0", "9,99999999999999999999999999999", "123456789012345678901234567890", "0,1e1", "1,e1", ",e1", "5 " & ChrW(9) & " " & ChrW(8364))
        P Num(s)
    Next
    Text_Numbers = Done()
End Function
Public Function Text_Dates() As String
    Dim s As Variant
    For Each s In Array("65535,5", "65536,5", "65537,5", "65600,5", "65635,5", "65636,5", "65486,5", "65485,5", "65437,5", _
        "65436,5", "67535,5", "67536,5", "75535,5", "75536,5", "2147483647,5", "2147483648,5", "99999,5", "100000,5", _
        "9999,5", "10000,5", "32767,5", "32768,5", "5,5", "5,13", "13,5", "13,13", "31,5", _
        "32,5", "2,30", "30,2", "30,02", "1,5,2000", "1,5,00", "1,2,3", "2000,5", "2000,13", _
        "5,2000", "13,2000", "12,99", "12,100", "12,50", "12,49", "12,1999", "100,5", "99,5", _
        "50,5", "49,5", "1.5", "1.5.", "1,5.", "1.5,2000", "1/5", "1-5", "1 5", _
        "1.5 2000", "1. 5. 2000", "1 .5", "1.13", "13.13", "30.2", "30.2.", "31.4", "29.2", _
        "1.1.45", "1.1.49", "1.1.50", "1.1.65537", "1.1.99999", "1.1.100", "1.1.99", "1.1.100000", "0.1.2000", _
        "1.0.2000", "1.1.0", "1.1.00", "1.1.000", "1.1.0000", "1.1.1", "32.1.2000", "1.32.2000", "2000.1.1", _
        "2000-1-1", "2000-01-01", "2000-13-01", "2000/2/1", "1/2/2000", "12/31/2000", "13/31/2000", "1.1.2000 1", "1.1.2000 1:", _
        "1.1.2000 1:2", "1.1.2000 24:00", "1.1.2000 23:59:59", "1.1.2000 23:59:60", "1.1.2000 1:2:3:4", "1:2 1.1.2000", "1:2", "1:2:3", "24:00", _
        "25:00", "1:60", "1:2:60", "0:0", "1 AM", "1 PM", "13 PM", "12 AM", "12 PM", _
        "1a", "1p", "1 a", "1:2 am", "1:2am", "1:2 p.m.", "1:2:3,5", "1:2:3.5", "1.2:3", _
        "1,2:3", "1 Uhr", "1:2 Uhr", "1.1.2000,1:2", "1.1.2000T1:2", "2000-01-01T01:02:03", "2000-01-01T01:02:03Z", "1.1.2000 1:2:3 AM", "1.1.2000 13:2 PM", _
        "1. Januar 2000", "1 Januar 2000", "Januar 1, 2000", "Januar 2000", "1 Januar", "Januar 1", "Januar", "1.Januar.2000", "1-Jan-2000", _
        "1 Jan 00", "Jan 1 2000", "2000 Januar 1", "1 January 2000", "May 1 2000", "Mai 1 2000", "1. März 2000", "1. Mrz 2000", "1. Mär 2000", _
        "1 Marz 2000", "1. Dezember 1999", "1. December 1999", "1. Dez 1999", "1. Dec 1999", "1. Okt. 1999", "1. Oct 1999", "1. J 2000", "1. Ja 2000", _
        "1. Janu 2000", "Montag, 3. Januar 2000", "Mo, 3.1.2000", "Mo 3.1.2000", "Monday, 3 January 2000", "Samstag 1.1.2000", "3.1.2000 Montag", "", "  ", _
        " 1.1.2000 ", "1.1.2000" & ChrW(9), "1.1.2000" & ChrW(10), "1", "1,5 ", "-1,5", "1e3", "&HFF", "36526", _
        "2958465", "2958466", "2958465,9", "-657434", "-657435", "-657434,9", "1.1.2000 " & ChrW(8364), ChrW(8364) & " 1", "Wahr", _
        "1.1.", "1..1", "1..1.2000", "..1", "1.1.2000.", "1/1.2000", "1/1-2000", "1,1.2000", "1.1,2000", _
        "1. 1", "1 . 1 . 2000", "01012000", "20000101", "1.1.2000 0:00", "30.12.1899", "31.12.1899", "30.12.1899 1:00", "29.12.1899 6:00", _
        "1.1.100", "31.12.9999", "1.1.10000", "31.12.9999 23:59:59")
        P Dat(s): P IsDate(s)
    Next
    Text_Dates = Done()
End Function
Public Function Text_Val() As String
    Dim s As Variant
    On Error Resume Next
    For Each s In Array("&H100000000", "&HFFFFFFFF", "&H1FFFFFFFF", "&H8000", "&HFFFF", "&H10000", "&H80000000", "&H7FFFFFFF", "&HFFFFFFFFFFFFFFFF", _
        "&H12345678901234567890", "&H8000&", "&HFFFF&", "&HFFFF%", "&H 1 2", "& H12", "&O17", "&O177777", "&O37777777777", _
        "&O77777777777777", "&O18", "&17", "&", "&H", "&HG", "-&HFF", "+&HFF", "1e400", _
        "-1e400", "1e-400", "1d5", "1D+5", "1e", "1e+", "1e+5", "1e 5", "1e5.5", _
        "1 2 3", "  12", "1" & ChrW(9) & "2", "1" & ChrW(10) & "2", "12abc", ".5.5", "-", "+5", "- 5", _
        "-+5", "--5", "1,5", "1.5", "1.234,5", "$5", "5%", "5&", "5#", _
        "(5)", "", "abc", " 5", "5 5", "0x10", "1E1E1", "123456789012345678901234567890", "0.1", _
        "-.5", "+.5e1", "5-", "1/2", "True", "00012", "1e0005")
        P Val(s)
    Next
    P Val(5.5): P Val(1E+20): P Val(True): P Val(#1/2/2000#): P Val(Empty): P Val(Null): P Val(5&): P Val(1.5@)
    Text_Val = Done()
End Function
' ---- Characters: what Asc makes of those beyond the code page
Public Function Text_Asc() As String
    Dim c As Long, s As String, from As Long, last As Long, n As Long, a As Long
    For c = 128 To 65535
        a = Asc(ChrW(c)) And &HFF
        If a <> 63 And a <> c Then
            s = s & Hex(c) & "=" & Hex(a) & " "
            n = n + 1
            If n Mod 32 = 0 Then s = s & vbLf
        End If
    Next
    Text_Asc = s
End Function
Public Function Text_AscNone() As String
    Dim c As Long, s As String, r As Variant
    On Error Resume Next
    For c = 128 To 255
        If Asc(ChrW(c)) = 63 Then s = s & Hex(c) & " "
    Next
    s = s & vbLf
    For c = 0 To 255
        If AscW(Chr(c)) <> c Then s = s & Hex(c) & "=" & Hex(AscW(Chr(c))) & " "
    Next
    Text_AscNone = s & vbLf & Len(StrConv(ChrW(8364) & "a" & ChrW(937) & ChrW(&HD83D) & ChrW(&HDE00), vbFromUnicode)) & " " & LenB(StrConv(ChrW(8364) & "a" & ChrW(937) & ChrW(&HD83D) & ChrW(&HDE00), vbFromUnicode)) & " " & Asc(ChrW(&HD83D) & ChrW(&HDE00)) & " " & Asc(ChrW(-1)) & " " & AscW(ChrW(-1)) & " " & AscW(ChrW(65535)) & " " & AscW(ChrW(&H8000)) & " " & AscW(ChrW(32768))
End Function
Public Function Text_CompareArguments() As String
    Dim n As Variant, s As String
    For Each n In Array(-1, 0, 1, 2, 3, 4, 5, 7, 1031, 1033, 65536, "1", 0.5, 0.6, Null, Empty)
        s = s & Shown(n) & ": " & Trying(0, n) & " | " & Trying(1, n) & " | " & Trying(2, n) & " | " & Trying(3, n) & " | " & Trying(4, n) & " | " & Trying(5, n) & vbLf
    Next
    Text_CompareArguments = s
End Function
Private Function Shown(ByVal n As Variant) As String
    If IsNull(n) Then Shown = "Null" Else Shown = TypeName(n) & " " & n
End Function
Private Function Trying(ByVal how As Long, ByVal n As Variant) As String
    On Error Resume Next
    Select Case how
        Case 0: Trying = InStr(1, "aBc", "b", n)
        Case 1: Trying = StrComp("a", "A", n)
        Case 2: Trying = Replace("aBc", "b", "x", 1, -1, n)
        Case 3: Trying = InStrRev("aBcb", "B", -1, n)
        Case 4: Trying = UBound(Split("aBcb", "B", -1, n))
        Case 5: Trying = UBound(Filter(Array("a", "B", "b"), "b", True, n))
    End Select
    If Err.Number <> 0 Then Trying = "E" & Err.Number
End Function

' ---- Bytes and texts
Public Function Bytes_All() As String
    Dim b() As Byte, c() As Byte, v As Variant, z As String, r As Variant, n As Long, f3(3) As Byte
    On Error Resume Next
    b = "ab": P UBound(b): P b(0): P b(1): P b(2): P b(3): z = b: P z
    v = b: P TypeName(v): P v & "": P Len(v): P LenB(v): P CStr(v): P v = "ab": P "ab" = v: P v > "aa": P VarType(v): P UBound(v): z = v: P z: P "x" & v: P v & v: P v + "c": P v & 5
    v = "ab": b = v: P UBound(b): b = CVar(5): P UBound(b): b = "": P UBound(b): b = vbNullString: P UBound(b): b = CVar(Empty): P UBound(b): b = CVar(Null): P UBound(b): Err.Clear
    b = StrConv("abc", vbFromUnicode): P UBound(b): P b(1): v = b: z = StrConv(v, vbUnicode): P z: z = b: P Len(z): P LenB(z): P AscW(z): P LenB(MidB(z, 3)): P AscB(MidB(z, 3, 1))
    P z = StrConv("abc", vbFromUnicode): b = z & z: P UBound(b): b = z: P UBound(b): P InStrB(z, StrConv("c", vbFromUnicode)): c = b: c(0) = 9: P b(0): v = b: P UCase(v): P Left(v, 1): P LeftB(v, 1) = ChrB(97)
    ReDim b(2): b(0) = 65: b(1) = 0: b(2) = 66: z = b: P Len(z): P LenB(z): P AscW(z): P Len(z & "|"): P LenB(z & "|"): P z = "A": P z > "A": P StrComp(z, "A"): P Hex(AscB(RightB(z, 1)))
    v = Array(1, 2): b = v: P UBound(b): Err.Clear: f3(0) = 97: f3(2) = 98: z = f3: P z: v = f3: P v & "!": P TypeName(v): P Asc(v): P AscW(v): P Trim(v): P Val(v): P CLng(v): Err.Clear: b = "12": v = b: P CLng(v): P v + 1: P v * 2: P Val(v): P IsNumeric(v): P CDbl(v): n = v: P n: P -v: P v = 12: P v And 4: P Not v
    P StrConv(v, vbUpperCase): P v Like "1*": P InStr(v, "2"): P Mid(v, 2): P Hex(v): P Format(v): P IsArray(v): P Replace(v, "1", "x"): P Split(v, "2")(0): P IIf(v, 1, 2): P CDate(v): P CBool(v): P Join(v, "-"): P Str(v): P Abs(v): P Sqr(v): P LCase(v): P StrReverse(v): P String(3, v): P Array(v)(0)(0)
    Bytes_All = Done()
End Function

' ---- What Err says
Private Function Named(ByVal s As String) As String
    Dim n As Variant, k As Long, z As String
    k = Err.Number: Named = s
    For Each n In Array(5, 9, 11, 440, 1000)
        z = Error$(n)
        If n = 440 Then s = Left$(s, IIf(Left$(s, Len(z)) = z, Len(z), Len(s)))
        If s = z And (n <> k Or k > 100) Then Named = "text of " & n
    Next
    If k = 5 Or k = 9 Then If s <> "" And s <> "mine" And s = Error$(k) Then Named = "own text"
End Function
Private Function Errs(ByVal n As Variant, Optional ByVal src As Variant, Optional ByVal text1 As Variant, Optional ByVal hf As Variant, Optional ByVal hc As Variant) As String
    On Error Resume Next
    Raising n, src, text1, hf, hc
    Errs = Err.Number & " | " & Err.Source
    Errs = Errs & " | " & Named(Err.Description)
    Errs = Errs & " | " & Err.HelpContext & " | " & IIf(Len(Err.HelpFile) > 8, "help", Err.HelpFile)
End Function
Private Sub Raising(ByVal n As Variant, ByVal src As Variant, ByVal text1 As Variant, ByVal hf As Variant, ByVal hc As Variant)
    If IsMissing(src) And IsMissing(text1) And IsMissing(hf) And IsMissing(hc) Then
        Err.Raise n
    ElseIf IsMissing(src) Then
        Err.Raise n, , text1
    ElseIf IsMissing(text1) Then
        Err.Raise n, src
    ElseIf IsMissing(hf) Then
        Err.Raise n, src, text1
    Else
        Err.Raise n, src, text1, hf, hc
    End If
End Sub
Public Function Err_Said() As String
    Dim s As String
    s = Errs(5) & vbLf & Errs(5, "me") & vbLf & Errs(5, "me", "mine") & vbLf & Errs(5, , "mine") & vbLf & Errs(5, "", "") & vbLf & Errs(5, "me", "mine", "f.chm", 7) & vbLf & Errs(1000, "me", "mine") & vbLf & Errs(1000, , "mine") & vbLf & Errs(vbObjectError + 5) & vbLf & Errs(vbObjectError + 5, "me", "mine") & vbLf & Errs(vbObjectError + 1000, "me") & vbLf & Errs(513, "me", "mine") & vbLf & Errs(9, "me", "mine")
    Err_Said = s
End Function
Public Function Err_Numbers() As String
    Dim n As Variant, s As String
    For Each n In Array(&H80004001, &H80004002, &H80004003, &H80004004, &H80004005, &H8000FFFF, &H8000000E, &H80070005, &H8007000E, &H80070057, &H80070002, &H80070003, &H80070020, &H80070035, &H800706BA, &H800A0005, &H800A03EC, &H800A01B6, &H80020001, &H80020003, &H80020004, &H80020005, &H80020006, &H80020007, &H80020008, &H80020009, &H8002000A, &H8002000B, &H8002000C, &H8002000D, &H8002000E, &H8002000F, &H80028017, &H80028018, &H8002801C, &H80028029, &H8002802B, &H80028CA0, &H80028CA1, &H80028CA2, &H80028CA3, &H80030002, &H80030003, &H80030004, &H80030005, &H80030008, &H80030050, &H80030070, &H80030100, &H80040111, &H80040112, &H80040154, &H800401E3, &H800401E4, &H800401E6, &H800401EA, &H800401F3, &H800401FD, &H80010105, &H80040005, &H80040200, 1, 2, 3, 4, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 28, 35, 47, 48, 49, 51, 52, 65535, 65536, -5, 0)
        s = s & Hex(n) & " = " & ErrNumber(n) & vbLf
    Next
    Err_Numbers = s
End Function
Private Function ErrNumber(ByVal n As Variant) As String
    On Error Resume Next
    Err.Raise n
    ErrNumber = Hex(Err.Number)
    ErrNumber = ErrNumber & " " & IIf(Err.Description Like Left(Error$(440), 10) & "*", "text of 440", IIf(Err.Description = Error$(1000), "text of 1000", "other"))
End Function
Public Function Err_Texts() As String
    Dim s As String
    On Error Resume Next
    s = Named(Error$(5)) & " | " & Err.Number & " | " & Err.Description & vbLf
    Err.Raise 1000, "me", "mine"
    s = s & Err.Description & " | " & Named(Error$(5)) & " | " & Err.Description & " | " & Error$ & " | " & Error(0) & " | " & Named(Error$(1000)) & " | " & Err.Number & vbLf
    s = s & Named(Error$(-1)) & " | " & Err.Number & vbLf
    s = s & Error$(65536) & " | " & Err.Number & vbLf
    Err.Clear
    s = s & Error$ & " | " & Len(Error(0)) & vbLf
    Err_Texts = s
End Function
Public Function Err_Line() As String
    Dim n As Long
    On Error Resume Next
32767 n = 1 / n
    Say
32768 n = 1 / 0
    Say
65535 n = 1 / n
    Say
65536 n = 1 / n
    Say
65537 n = 1 / n
    Say
2147483646 n = 1 / n
    Say
0 n = 1 / n
    Say
7 n = 1 / n: On Error Resume Next
    Say
8 n = 1 / n: On Error GoTo 0
    Say
    On Error Resume Next
9 n = 1 / n: On Error GoTo -1
    Say
10 n = 1 / n: Quiet3
    Say
11 n = 1 / n: Quiet4
    Say
12 n = 1 / n: Err.Clear
    Say
13 n = 1 / n: Err.Raise 0
    Say
14
    Say
    Err_Line = Done()
End Function
Private Sub Say()
    Dim k As Long
    k = Erl: Err.Clear: P k
End Sub
Private Sub Quiet3()
End Sub
Private Sub Quiet4()
    On Error Resume Next
    Err.Raise 5
End Sub

' ---- Lengths of declared variables are constants: which type they have
Public Function Len_Types() As String
    Dim i As Integer, l As Long, y As Byte, c As Currency, d As Double, s As Single, t As Date, b As Boolean, z As String, q As LongLong, v As Variant, f As Fixed1, z3 As String * 3, p1 As LongPtr, a(3) As Long, e As VbMsgBoxResult
    On Error Resume Next
    P Len(i): P Len(l): P Len(y): P Len(c): P Len(d): P Len(s): P Len(t): P Len(b): P Len(z): P Len(q): P Len(v): P Len(f): P Len(z3): P Len(p1): P Len(a(1)): P Len(e): P Len(f.s): P Len(f.n)
    P LenB(i): P LenB(l): P LenB(y): P LenB(c): P LenB(d): P LenB(s): P LenB(t): P LenB(b): P LenB(z): P LenB(q): P LenB(v): P LenB(f): P LenB(z3): P LenB(p1): P LenB(a(1)): P LenB(e): P LenB(f.s): P LenB(f.n)
    P Len(i) * 20000
    Len_Types = Done()
End Function
Public Function Conditional_Values() As String
    #If VBA6 = 1 Then
        P "VBA6 = 1"
    #End If
    #If Win64 = 1 Then
        P "Win64 = 1"
    #End If
    #If Win64 = True Then
        P "Win64 = True"
    #End If
    #If Win32 = 1 Then
        P "Win32 = 1"
    #End If
    #If Win32 = -1 Then
        P "Win32 = -1"
    #End If
    #If Win16 = 0 Then
        P "Win16 = 0"
    #End If
    #If Mac = 0 Then
        P "Mac = 0"
    #End If
    #If VBA7 + Win64 = 2 Then
        P "2"
    #End If
    #If Not VBA7 Then
        P "Not VBA7"
    #End If
    #If Not Win16 Then
        P "Not Win16"
    #End If
    #If Unknown = 0 Then
        P "Unknown = 0"
    #End If
    #If Unknown = "" Then
        P "Unknown = empty"
    #End If
    #Const A1 = VBA7 * 5
    #If A1 = 5 Then
        P "5"
    #End If
    #Const A2 = "a" & 1
    #If A2 = "a1" Then
        P "a1"
    #End If
    #Const A3 = #1/2/2000# + 1
    #If A3 = #1/3/2000# Then
        P "date"
    #End If
    #If "a" Like "[a-c]" Then
        P "like"
    #End If
    Conditional_Values = Done()
End Function

' ---- Order: a Variant beside a call, arguments, fields
Private Function Change() As Long
    held = held + 10: heldLong = heldLong + 10: Change = 100
End Function
Private Function ChangeV(v As Variant) As Long
    v = v + 10: ChangeV = 100
End Function
Private Function Both(ByVal a As Variant, ByVal b As Variant) As String
    Both = a & "," & b
End Function
Private Function BothLong(ByVal a As Long, ByVal b As Long) As String
    BothLong = a & "," & b
End Function
Public Function Order_More() As String
    Dim v As Variant, l As Long, a(2) As Variant, u As Pair1, z As String, i As Long
    On Error Resume Next
    held = 1: heldLong = 1: P held + Change(): P held
    heldLong = 1: P heldLong + Change(): P heldLong * 2 + Change()
    held = 1: P held * 2 + Change()
    held = 1: P Both(held, Change()): P Both(held + 0, Change()): heldLong = 1: P Both(heldLong, Change()): P BothLong(heldLong, Change()): P BothLong(heldLong + 0, Change()): P Both((heldLong), Change()): P Both((held), Change())
    a(1) = 1: P a(1) + ChangeV(a(1)): a(1) = 1: P Both(a(1), ChangeV(a(1)))
    u.v = 1: P u.v + ChangeV(u.v): u.v = 1: P Both(u.v, ChangeV(u.v))
    v = 1: P v = ChangeV(v) - 89: v = 1: P Both(v, ChangeV(v)): v = 1: P Both(-v, ChangeV(v)): v = 1: P Max2(v, ChangeV(v))
    v = 1: a(ChangeV(v) - 100) = v: P a(0)
    v = 1: v = v + ChangeV(v) + v: P v
    v = 1: If v < ChangeV(v) - 95 Then P "less" Else P "not less"
    held = 1: Select Case held: Case Change(): P "a": Case 11: P "eleven": Case 1: P "one": Case Else: P held: End Select
    Order_More = Done()
End Function
Private Function Max2(ParamArray p() As Variant) As String
    Max2 = p(0) & "," & p(1)
End Function

' ---- ReDim of what a Variant holds; errors that leave an array without bounds
Public Function Array_More() As String
    Dim v As Variant, a() As Long, b(2) As Integer, s() As String, n As Long, x As Variant
    On Error Resume Next
    v = b: ReDim v(4): P TypeName(v): ReDim Preserve v(5): P TypeName(v): v = Array(1): ReDim v(1): P TypeName(v): v = Split("a b"): ReDim v(3): P TypeName(v): P v(0) & "|": v = Empty: ReDim v(1): P TypeName(v): ReDim v(1) As Byte: P TypeName(v)
    v = b: ReDim v(1) As Double: P TypeName(v): v = b: ReDim Preserve v(3) As Double: P TypeName(v): P Err.Number: Err.Clear: v = 5: ReDim v(1): P TypeName(v): v = 5: ReDim Preserve v(2): P TypeName(v): Set v = New Collection: ReDim v(1): P TypeName(v)
    ReDim a(5): ReDim a(3 To 1): P UBound(a): ReDim a(5): ReDim a(-5): P UBound(a): ReDim a(5): ReDim Preserve a(3 To 1): P UBound(a): ReDim a(5): ReDim Preserve a(1 To 7): P UBound(a)
    ReDim a(5): ReDim a("x"): P UBound(a): ReDim a(2147483647): P UBound(a): P Err.Number: Err.Clear
    ReDim a(5): ReDim a(2147483646): P UBound(a): P Err.Number: Err.Clear: ReDim a(5): ReDim a(-2147483648# To 0): P Err.Number: Err.Clear: P UBound(a)
    ReDim a(1 To 2, 1 To 3): ReDim Preserve a(1 To 2, 1 To 5): P UBound(a, 2): ReDim Preserve a(1 To 2, 0 To 5): P Err.Number: Err.Clear: P UBound(a, 2): ReDim Preserve a(0 To 2, 1 To 5): P Err.Number: Err.Clear
    ReDim s(1.5): P UBound(s): ReDim s(2.5): P UBound(s): ReDim s("3"): P UBound(s): ReDim s(True To 1): P LBound(s)
    n = 3: ReDim s(n, n - 1, 1 To n): P UBound(s, 3): P LBound(s, 3): P UBound(s, 2): P UBound(s, "1"): P UBound(s, 1.5): P UBound(s, Null): Err.Clear
    x = Array(1, 2, 3): x(1) = Array(4, 5): ReDim Preserve x(1): P x(1)(1)
    Array_More = Done()
End Function
'== Texts1 class
Option Compare Text
Private Function T1(ByVal a As Variant, ByVal b As Variant) As String
    Dim z As String
    On Error Resume Next
    z = a
    T1 = IIf(a = b, "=", "") & IIf(a < b, "<", "") & IIf(a > b, ">", "") & "/" & IIf(z = b, "=", "") & IIf(z < b, "<", "") & IIf(z > b, ">", "") & "/" & IIf(z Like b, "like", "") & "/" & InStr(a, b) & "/" & InStr(1, a, b) & "/" & StrComp(a, b) & "/" & Replace(a, b, "_") & "/" & InStrRev(a, b) & "/" & UBound(Split(a, b)) & "/" & UBound(Filter(Array(a), b))
    If Err.Number <> 0 Then T1 = T1 & "E" & Err.Number
End Function
Public Function All() As String
    Dim s As String
    s = T1("a", "A") & " | " & T1("a", "b") & " | " & T1("B", "a") & " | " & T1("a", 5) & " | " & T1("5", 5) & " | " & T1("Stra" & Chr(223) & "e", "STRASSE") & " | " & T1("abc", "B") & " | " & T1(Chr(228), Chr(196)) & " | " & T1(Chr(228), "a") & " | " & T1("", "") & " | " & T1("a-b", "ab") & " | " & T1("a b", "a" & Chr(160) & "b")
    Select Case "abc"
        Case "ABC": s = s & " case"
        Case Else: s = s & " no case"
    End Select
    All = s
End Function
