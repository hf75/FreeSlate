' The functions of texts.
'== Questions
Option Explicit

Public Function Text_Parts1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Left("abc", 2): P r
    r = Empty: r = Left("abc", 0): P r
    r = Empty: r = Left("abc", 5): P r
    r = Empty: r = Left("abc", -1): P r
    r = Empty: r = Left(Null, 2): P r
    r = Empty: r = Left$(Null, 2): P r
    r = Empty: r = Left("abc", 1.5): P r
    r = Empty: r = Left("abc", 2.5): P r
    r = Empty: r = Left("abc", Null): P r
    r = Empty: r = Left(123, 2): P r
    r = Empty: r = Left(Empty, 1): P r
    r = Empty: r = Left("abc", "2"): P r
    r = Empty: r = Left("abc", "x"): P r
    r = Empty: r = Left(CVErr(5), 1): P r
    r = Empty: r = Left(True, 2): P r
    r = Empty: r = Right("abc", 2): P r
    r = Empty: r = Right("abc", 0): P r
    r = Empty: r = Right("abc", 5): P r
    r = Empty: r = Right("abc", -1): P r
    r = Empty: r = Right(Null, 2): P r
    r = Empty: r = Right(1.5, 2): P r
    r = Empty: r = Mid("abcdef", 2, 3): P r
    r = Empty: r = Mid("abcdef", 2): P r
    r = Empty: r = Mid("abcdef", 6, 5): P r
    r = Empty: r = Mid("abcdef", 7): P r
    r = Empty: r = Mid("abcdef", 10, 2): P r
    r = Empty: r = Mid("abcdef", 0, 2): P r
    r = Empty: r = Mid("abcdef", -1): P r
    r = Empty: r = Mid("abcdef", 2, -1): P r
    r = Empty: r = Mid("abcdef", 2, 0): P r
    r = Empty: r = Mid("abcdef", 2, Null): P r
    r = Empty: r = Mid(Null, 1, 1): P r
    r = Empty: r = Mid(Null, 0): P r
    r = Empty: r = Mid$(Null, 1): P r
    r = Empty: r = Mid("abcdef", 1.5, 1.5): P r
    r = Empty: r = Mid(12345, 2, 2): P r
    r = Empty: r = TypeName(Mid("abc", 1, 1)): P r
    r = Empty: r = TypeName(Left$("abc", 1)): P r
    r = Empty: r = Len("abc"): P r
    r = Empty: r = Len(""): P r
    Text_Parts1 = Done()
End Function

Public Function Text_Parts2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Len(Null): P r
    r = Empty: r = Len(Empty): P r
    r = Empty: r = Len(CVar(1.5)): P r
    r = Empty: r = Len(CVar(#1/2/2000#)): P r
    r = Empty: r = Len(CVar(True)): P r
    r = Empty: r = LenB("abc"): P r
    r = Empty: r = LenB(Null): P r
    r = Empty: r = LenB(CVar(12345)): P r
    r = Empty: r = LenB(""): P r
    r = Empty: r = Len(CVErr(5)): P r
    r = Empty: r = Len(CVar(CByte(5))): P r
    Text_Parts2 = Done()
End Function

Public Function Text_Case() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = UCase("aäßéz1"): P r
    r = Empty: r = LCase("AÄÉZ1"): P r
    r = Empty: r = UCase(Null): P r
    r = Empty: r = UCase$(Null): P r
    r = Empty: r = UCase(ChrW$(255)): P r
    r = Empty: r = AscW(UCase(ChrW$(255))): P r
    r = Empty: r = AscW(LCase(ChrW$(304))): P r
    r = Empty: r = AscW(UCase(ChrW$(305))): P r
    r = Empty: r = AscW(UCase(ChrW$(956))): P r
    r = Empty: r = AscW(UCase(ChrW$(181))): P r
    r = Empty: r = AscW(LCase(ChrW$(937))): P r
    r = Empty: r = AscW(UCase(ChrW$(454))): P r
    r = Empty: r = AscW(UCase(ChrW$(1078))): P r
    r = Empty: r = Len(UCase("ß")): P r
    r = Empty: r = UCase(1.5): P r
    r = Empty: r = UCase(True): P r
    r = Empty: r = Trim("  a b  "): P r
    r = Empty: r = LTrim("  a b  "): P r
    r = Empty: r = RTrim("  a b  "): P r
    r = Empty: r = Len(Trim(Chr$(160) & "a" & Chr$(160))): P r
    r = Empty: r = Len(Trim(vbTab & "a")): P r
    r = Empty: r = Trim(Null): P r
    r = Empty: r = Trim$(Null): P r
    r = Empty: r = Trim(5): P r
    r = Empty: r = Len(Trim("   ")): P r
    r = Empty: r = Space(3) & "|": P r
    r = Empty: r = Space(0) & "|": P r
    r = Empty: r = Space(-1): P r
    r = Empty: r = Space(1.5) & "|": P r
    r = Empty: r = Space(2.5) & "|": P r
    r = Empty: r = Space("2") & "|": P r
    r = Empty: r = Space(Null): P r
    r = Empty: r = String(3, "abc"): P r
    r = Empty: r = String(3, 65): P r
    r = Empty: r = String(3, 321): P r
    r = Empty: r = String(3, ""): P r
    r = Empty: r = String(0, "a"): P r
    r = Empty: r = String(-1, "a"): P r
    r = Empty: r = String(3, Null): P r
    r = Empty: r = String(Null, "a"): P r
    r = Empty: r = String(2, 228): P r
    r = Empty: r = String$(2, "ab"): P r
    r = Empty: r = String(2, "65"): P r
    r = Empty: r = String(2, 65.5): P r
    r = Empty: r = String(2, -1): P r
    r = Empty: r = AscW(String(1, 8364)): P r
    r = Empty: r = AscW(String(1, 128)): P r
    r = Empty: r = String(2, Empty): P r
    r = Empty: r = String(2, True): P r
    r = Empty: r = StrReverse("abc"): P r
    r = Empty: r = StrReverse(""): P r
    r = Empty: r = StrReverse(Null): P r
    r = Empty: r = StrReverse(123): P r
    r = Empty: r = StrReverse(Empty): P r
    Text_Case = Done()
End Function

Public Function Text_Codes() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Asc("A"): P r
    r = Empty: r = Asc(""): P r
    r = Empty: r = Asc("ABC"): P r
    r = Empty: r = Asc(Null): P r
    r = Empty: r = Asc(ChrW$(8364)): P r
    r = Empty: r = Asc(ChrW$(937)): P r
    r = Empty: r = Asc(ChrW$(26085)): P r
    r = Empty: r = Asc(5): P r
    r = Empty: r = Asc("ä"): P r
    r = Empty: r = Asc(ChrW$(8222)): P r
    r = Empty: r = Asc(ChrW$(129)): P r
    r = Empty: r = AscW("A"): P r
    r = Empty: r = AscW(ChrW$(8364)): P r
    r = Empty: r = AscW(ChrW$(65535)): P r
    r = Empty: r = AscW(ChrW$(40000)): P r
    r = Empty: r = AscW(""): P r
    r = Empty: r = AscB("A"): P r
    r = Empty: r = AscB(ChrW$(8364)): P r
    r = Empty: r = AscB(""): P r
    r = Empty: r = Chr(65): P r
    r = Empty: r = Chr(0) = vbNullChar: P r
    r = Empty: r = Chr(255): P r
    r = Empty: r = Chr(256): P r
    r = Empty: r = Chr(-1): P r
    r = Empty: r = AscW(Chr(128)): P r
    r = Empty: r = AscW(Chr(129)): P r
    r = Empty: r = AscW(Chr(130)): P r
    r = Empty: r = AscW(Chr(149)): P r
    r = Empty: r = AscW(Chr(159)): P r
    r = Empty: r = Chr(65.5): P r
    r = Empty: r = Chr("65"): P r
    r = Empty: r = Chr(Null): P r
    r = Empty: r = Chr("a"): P r
    r = Empty: r = TypeName(Chr(65)): P r
    r = Empty: r = ChrW(65): P r
    r = Empty: r = ChrW(65535) = ChrW(-1): P r
    r = Empty: r = ChrW(-32768) = ChrW(32768): P r
    r = Empty: r = ChrW(65536): P r
    r = Empty: r = ChrW(-32769): P r
    r = Empty: r = ChrW(-1)  = "": P r
    r = Empty: r = LenB(ChrB(65)): P r
    r = Empty: r = Len(ChrB(65)): P r
    r = Empty: r = AscB(ChrB(200)): P r
    r = Empty: r = ChrB(256): P r
    r = Empty: r = LenB(ChrB(65) & ChrB(66)): P r
    r = Empty: r = ChrB(65) & ChrB(0): P r
    r = Empty: r = ChrB(65) & ChrB(66) = ChrW(&H4241): P r
    r = Empty: r = LeftB("abc", 2): P r
    r = Empty: r = LenB(LeftB("abc", 3)): P r
    r = Empty: r = Len(LeftB("abc", 3)): P r
    r = Empty: r = LenB(RightB("abc", 3)): P r
    r = Empty: r = RightB("abc", 2): P r
    r = Empty: r = MidB("abc", 3, 2): P r
    r = Empty: r = MidB("abc", 3): P r
    r = Empty: r = LenB(MidB("abc", 2, 3)): P r
    r = Empty: r = AscB(MidB("abc", 3, 1)): P r
    r = Empty: r = AscB(MidB("abc", 2, 1)): P r
    r = Empty: r = MidB("abc", 0): P r
    r = Empty: r = LenB(LeftB("abc", 3) & "x"): P r
    r = Empty: r = LenB(LeftB("abc", 3) & LeftB("abc", 3)): P r
    r = Empty: r = InStrB("abcabc", "c"): P r
    r = Empty: r = InStrB(6, "abcabc", "c"): P r
    r = Empty: r = InStrB("abc", ChrB(0)): P r
    r = Empty: r = InStrB(1, "abc", "B", vbTextCompare): P r
    r = Empty: r = InStrB("abc", ""): P r
    r = Empty: r = InStrB("", "a"): P r
    Text_Codes = Done()
End Function

Public Function Text_Find() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = InStr("abcabc", "c"): P r
    r = Empty: r = InStr(4, "abcabc", "c"): P r
    r = Empty: r = InStr("abc", "x"): P r
    r = Empty: r = InStr("", "a"): P r
    r = Empty: r = InStr("abc", ""): P r
    r = Empty: r = InStr(3, "abc", ""): P r
    r = Empty: r = InStr(4, "abc", ""): P r
    r = Empty: r = InStr(5, "abc", ""): P r
    r = Empty: r = InStr(4, "abc", "c"): P r
    r = Empty: r = InStr(0, "abc", "a"): P r
    r = Empty: r = InStr(-1, "abc", "a"): P r
    r = Empty: r = InStr(Null, "a"): P r
    r = Empty: r = InStr("a", Null): P r
    r = Empty: r = InStr(Null, "a", "b"): P r
    r = Empty: r = InStr(1, "ABC", "b"): P r
    r = Empty: r = InStr(1, "ABC", "b", vbTextCompare): P r
    r = Empty: r = InStr(1, "ABC", "b", vbBinaryCompare): P r
    r = Empty: r = InStr(1, "ABC", "b", 5): P r
    r = Empty: r = InStr(1, "ABC", "b", vbDatabaseCompare): P r
    r = Empty: r = InStr(1, "straße", "SS", vbTextCompare): P r
    r = Empty: r = InStr(1, "strasse", "ß", vbTextCompare): P r
    r = Empty: r = InStr(1, "abÄc", "ä", vbTextCompare): P r
    r = Empty: r = InStr(1, "abc", "Ä", vbTextCompare): P r
    r = Empty: r = InStr(1, "é", "e", vbTextCompare): P r
    r = Empty: r = InStr(12345, 3): P r
    r = Empty: r = InStr("abc", Empty): P r
    r = Empty: r = InStr(1.5, "aabbaa", "a"): P r
    r = Empty: r = InStr("2", "abcabc", "c"): P r
    r = Empty: r = InStr(1, "", ""): P r
    r = Empty: r = InStr("", ""): P r
    r = Empty: r = TypeName(InStr("a", "a")): P r
    r = Empty: r = InStrRev("abcabc", "c"): P r
    r = Empty: r = InStrRev("abcabc", "c", 5): P r
    r = Empty: r = InStrRev("abcabc", "c", 3): P r
    r = Empty: r = InStrRev("abcabc", "c", -1): P r
    r = Empty: r = InStrRev("abcabc", "c", 0): P r
    r = Empty: r = InStrRev("abcabc", "c", 7): P r
    r = Empty: r = InStrRev("abcabc", ""): P r
    r = Empty: r = InStrRev("abcabc", "", 3): P r
    r = Empty: r = InStrRev("", "a"): P r
    r = Empty: r = InStrRev("", ""): P r
    r = Empty: r = InStrRev("abc", "C", , vbTextCompare): P r
    r = Empty: r = InStrRev(Null, "a"): P r
    r = Empty: r = InStrRev("a", Null): P r
    r = Empty: r = InStrRev("abcabc", "bc", 5): P r
    r = Empty: r = InStrRev("abcabc", "bc", 6): P r
    r = Empty: r = InStrRev("aaa", "aa"): P r
    r = Empty: r = InStrRev("abcabc", "c", -2): P r
    r = Empty: r = InStrRev("ABC", "b"): P r
    Text_Find = Done()
End Function

Public Function Text_Replace() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Replace("abcabc", "b", "x"): P r
    r = Empty: r = Replace("abcabc", "b", ""): P r
    r = Empty: r = Replace("abcabc", "", "x"): P r
    r = Empty: r = Replace("", "a", "x"): P r
    r = Empty: r = Replace("abcabc", "b", "x", 3): P r
    r = Empty: r = Replace("abcabc", "b", "x", 1, 1): P r
    r = Empty: r = Replace("abcabc", "b", "x", 1, 0): P r
    r = Empty: r = Replace("abcabc", "b", "x", 1, -1): P r
    r = Empty: r = Replace("abcabc", "b", "x", 1, -2): P r
    r = Empty: r = Replace("abcabc", "b", "x", 0): P r
    r = Empty: r = Replace("abcabc", "b", "x", 7): P r
    r = Empty: r = Replace("abcabc", "b", "x", 10): P r
    r = Empty: r = Replace("ABC", "b", "x"): P r
    r = Empty: r = Replace("ABC", "b", "x", , , vbTextCompare): P r
    r = Empty: r = Replace(Null, "a", "b"): P r
    r = Empty: r = Replace("a", Null, "b"): P r
    r = Empty: r = Replace("a", "a", Null): P r
    r = Empty: r = Replace("aaa", "aa", "b"): P r
    r = Empty: r = Replace(12321, 2, 5): P r
    r = Empty: r = Replace("abc", "c", "ccc"): P r
    r = Empty: r = Replace("Straße", "SS", "x", , , vbTextCompare): P r
    r = Empty: r = Replace("äÄ", "Ä", "o", , , vbTextCompare): P r
    r = Empty: r = Join(Split("a b c"), "|"): P r
    r = Empty: r = Join(Split("a,b,,c", ","), "|"): P r
    r = Empty: r = UBound(Split("", ",")): P r
    r = Empty: r = LBound(Split("a", ",")): P r
    r = Empty: r = UBound(Split("a", ",")): P r
    r = Empty: r = Join(Split("a,b,c", ",", 2), "|"): P r
    r = Empty: r = Join(Split("a,b,c", ",", 0), "|"): P r
    r = Empty: r = UBound(Split("a,b,c", ",", 0)): P r
    r = Empty: r = Join(Split("a,b,c", ",", 1), "|"): P r
    r = Empty: r = Join(Split("a,b,c", ",", -1), "|"): P r
    r = Empty: r = Join(Split("a,b,c", ",", -2), "|"): P r
    r = Empty: r = Join(Split("a,b,c", ""), "|"): P r
    r = Empty: r = Join(Split("axbXc", "x"), "|"): P r
    r = Empty: r = Join(Split("axbXc", "x", , vbTextCompare), "|"): P r
    r = Empty: r = Join(Split("a  b", " "), "|"): P r
    r = Empty: r = Join(Split("abcabc", "bc"), "|"): P r
    r = Empty: r = TypeName(Split("a b")): P r
    r = Empty: r = Split(Null): P r
    r = Empty: r = Join(Array(1, 2.5, "x"), ", "): P r
    r = Empty: r = Join(Array(1, 2, 3)): P r
    r = Empty: r = Join(Array(1, 2, 3), ""): P r
    r = Empty: r = Join(Array(), ","): P r
    r = Empty: r = Join(Array(1, Null), ","): P r
    r = Empty: r = Join(Array(1, Empty, True, #1/2/2000#), ","): P r
    r = Empty: r = Join(Array("a"), ","): P r
    r = Empty: r = Join(5): P r
    r = Empty: r = Join(Array(1, CVErr(5)), ","): P r
    r = Empty: r = Join(Filter(Array("abc", "bcd", "cde"), "bc"), "|"): P r
    r = Empty: r = Join(Filter(Array("abc", "bcd", "cde"), "bc", False), "|"): P r
    r = Empty: r = Join(Filter(Array("abc", "BCD"), "bc", True, vbTextCompare), "|"): P r
    r = Empty: r = UBound(Filter(Array("abc"), "x")): P r
    r = Empty: r = Join(Filter(Array("abc", "b"), ""), "|"): P r
    r = Empty: r = TypeName(Filter(Array("a"), "a")): P r
    r = Empty: r = Join(Filter(Array(1, 12, 3), 1), "|"): P r
    r = Empty: r = LBound(Filter(Array("abc"), "x")): P r
    Text_Replace = Done()
End Function

Public Function Text_Compare() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = StrComp("a", "b"): P r
    r = Empty: r = StrComp("b", "a"): P r
    r = Empty: r = StrComp("a", "a"): P r
    r = Empty: r = StrComp("a", "A"): P r
    r = Empty: r = StrComp("a", "A", vbTextCompare): P r
    r = Empty: r = StrComp("a", "B", vbTextCompare): P r
    r = Empty: r = StrComp("ä", "z", vbTextCompare): P r
    r = Empty: r = StrComp("ä", "z", vbBinaryCompare): P r
    r = Empty: r = StrComp("ä", "a", vbTextCompare): P r
    r = Empty: r = StrComp("ß", "ss", vbTextCompare): P r
    r = Empty: r = StrComp("a-b", "ab", vbTextCompare): P r
    r = Empty: r = StrComp("co-op", "coop", vbTextCompare): P r
    r = Empty: r = StrComp("co-op", "copa", vbTextCompare): P r
    r = Empty: r = StrComp("", "a"): P r
    r = Empty: r = StrComp(Null, "a"): P r
    r = Empty: r = StrComp("a", Null): P r
    r = Empty: r = StrComp("1", 1): P r
    r = Empty: r = StrComp("a", "b", 5): P r
    r = Empty: r = StrComp("é", "e", vbTextCompare): P r
    r = Empty: r = StrComp("é", "f", vbTextCompare): P r
    r = Empty: r = StrComp("_", "a", vbTextCompare): P r
    r = Empty: r = StrComp("1", "a", vbTextCompare): P r
    r = Empty: r = StrComp("a", "a ", vbTextCompare): P r
    r = Empty: r = StrComp(" ", "_", vbTextCompare): P r
    r = Empty: r = StrComp("'a", "a", vbTextCompare): P r
    r = Empty: r = StrComp("" & ChrW$(65345) & "", "a", vbTextCompare): P r
    r = Empty: r = StrComp(ChrW$(12354), ChrW$(12450), vbTextCompare): P r
    r = Empty: r = "a" < "B": P r
    r = Empty: r = "a" = "A": P r
    r = Empty: r = "Z" < "a": P r
    r = Empty: r = "ä" > "z": P r
    r = Empty: r = "" < "a": P r
    r = Empty: r = "a" < "aa": P r
    r = Empty: r = "a" & Chr$(0) = "a": P r
    r = Empty: r = "a" & ChrW$(173) = "a": P r
    r = Empty: r = StrComp("a" & ChrW$(173), "a", vbTextCompare): P r
    r = Empty: r = StrComp("a" & Chr$(0), "a", vbTextCompare): P r
    Text_Compare = Done()
End Function

Public Function Text_Convert1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = StrConv("hello wORLD", vbUpperCase): P r
    r = Empty: r = StrConv("hello wORLD", vbLowerCase): P r
    r = Empty: r = StrConv("hello wORLD", vbProperCase): P r
    r = Empty: r = StrConv("hello-world foo_bar o'neil (x) 3rd a.b,c;d", vbProperCase): P r
    r = Empty: r = StrConv("ä ö éa ßa" & vbTab & "tab" & vbLf & "line" & Chr$(0) & "nul" & Chr$(160) & "nb", vbProperCase): P r
    r = Empty: r = StrConv("", vbProperCase): P r
    r = Empty: r = StrConv(Null, vbUpperCase): P r
    r = Empty: r = LenB(StrConv("abc", vbFromUnicode)): P r
    r = Empty: r = LenB(StrConv("abä" & ChrW$(8364) & ChrW$(937), vbFromUnicode)): P r
    r = Empty: r = AscB(MidB$(StrConv(ChrW$(8364), vbFromUnicode), 1, 1)): P r
    r = Empty: r = AscB(MidB$(StrConv(ChrW$(26085), vbFromUnicode), 1, 1)): P r
    r = Empty: r = StrConv(StrConv("abäx", vbFromUnicode), vbUnicode): P r
    r = Empty: r = StrConv("ab", vbUnicode) = "a" & Chr$(0) & "b" & Chr$(0): P r
    r = Empty: r = StrConv(12.5, vbUpperCase): P r
    r = Empty: r = TypeName(StrConv("abc", vbFromUnicode)): P r
    r = Empty: r = StrConv("aB", 1 + 2): P r
    r = Empty: r = Val("12abc"): P r
    r = Empty: r = Val("  1 2 3 "): P r
    r = Empty: r = Val("1.5"): P r
    r = Empty: r = Val("1,5"): P r
    r = Empty: r = Val("&HFF"): P r
    r = Empty: r = Val("&HFFFF"): P r
    r = Empty: r = Val("&HFFFF&"): P r
    r = Empty: r = Val("&H8000"): P r
    r = Empty: r = Val("&H10000"): P r
    r = Empty: r = Val("&HFFFFFFFF"): P r
    r = Empty: r = Val("&H100000000"): P r
    r = Empty: r = Val("&O17"): P r
    r = Empty: r = Val("&17"): P r
    r = Empty: r = Val("1e3"): P r
    r = Empty: r = Val("1d3"): P r
    r = Empty: r = Val("1e"): P r
    r = Empty: r = Val("1e+"): P r
    r = Empty: r = Val("1e+x"): P r
    r = Empty: r = Val("-5"): P r
    r = Empty: r = Val("- 5"): P r
    r = Empty: r = Val("+5"): P r
    r = Empty: r = Val("--5"): P r
    r = Empty: r = Val("5-"): P r
    r = Empty: r = Val("5%"): P r
    r = Empty: r = Val("1.2.3"): P r
    r = Empty: r = Val(".5"): P r
    r = Empty: r = Val("."): P r
    r = Empty: r = Val(""): P r
    r = Empty: r = Val("abc"): P r
    r = Empty: r = Val("1" & vbTab & "2"): P r
    r = Empty: r = Val("1" & vbLf & "2"): P r
    r = Empty: r = Val(vbCrLf & "7"): P r
    r = Empty: r = Val("1e400"): P r
    r = Empty: r = Val("1e-400"): P r
    r = Empty: r = Val("1 e 3"): P r
    r = Empty: r = Val("&H F F"): P r
    r = Empty: r = Val("&HG"): P r
    r = Empty: r = Val("&"): P r
    r = Empty: r = Val(Null): P r
    r = Empty: r = Val(5.5): P r
    r = Empty: r = Val(Chr$(160) & "5"): P r
    r = Empty: r = Val("5!"): P r
    r = Empty: r = Val("123456789012345678901234567890"): P r
    r = Empty: r = Val("True"): P r
    r = Empty: r = Val("$5"): P r
    r = Empty: r = Val("0x10"): P r
    r = Empty: r = Val("1e2e3"): P r
    r = Empty: r = Val("1.7976931348623157E+308"): P r
    r = Empty: r = Str(5): P r
    r = Empty: r = Str(-5): P r
    r = Empty: r = Str(0): P r
    r = Empty: r = Str(1.5): P r
    r = Empty: r = Str(0.5): P r
    r = Empty: r = Str(-0.5): P r
    r = Empty: r = Str(1E+20): P r
    r = Empty: r = Str(1.5!): P r
    r = Empty: r = Str(1.5@): P r
    Text_Convert1 = Done()
End Function

Public Function Text_Convert2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Str(True): P r
    r = Empty: r = Str("5"): P r
    r = Empty: r = Str("5,5"): P r
    r = Empty: r = Str("abc"): P r
    r = Empty: r = Str(Null): P r
    r = Empty: r = Str$(Null): P r
    r = Empty: r = Str(Empty): P r
    r = Empty: r = Str(#1/2/2000#): P r
    r = Empty: r = Str(CDec(1.5)): P r
    r = Empty: r = Hex(255): P r
    r = Empty: r = Hex(-1): P r
    r = Empty: r = Hex(-1&): P r
    r = Empty: r = Hex(-1^): P r
    r = Empty: r = Hex(65535): P r
    r = Empty: r = Hex(15.5): P r
    r = Empty: r = Hex(16.5): P r
    r = Empty: r = Hex("255"): P r
    r = Empty: r = Hex(Null): P r
    r = Empty: r = Hex(Empty): P r
    r = Empty: r = Hex(True): P r
    r = Empty: r = Hex(2147483648#): P r
    r = Empty: r = Hex(-2147483649#): P r
    r = Empty: r = Hex(1E+19): P r
    r = Empty: r = Hex("abc"): P r
    r = Empty: r = Oct(8): P r
    r = Empty: r = Oct(-1): P r
    r = Empty: r = Oct(-1&): P r
    r = Empty: r = Oct(Null): P r
    r = Empty: r = Oct(8.5): P r
    r = Empty: r = Hex$(Null): P r
    Text_Convert2 = Done()
End Function

Public Function Text_Like() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = "abc" Like "a*": P r
    r = Empty: r = "abc" Like "*c": P r
    r = Empty: r = "abc" Like "a?c": P r
    r = Empty: r = "abc" Like "a??c": P r
    r = Empty: r = "a1c" Like "a#c": P r
    r = Empty: r = "abc" Like "a#c": P r
    r = Empty: r = "abc" Like "a[a-c]c": P r
    r = Empty: r = "abc" Like "a[!a-c]c": P r
    r = Empty: r = "a-c" Like "a[-a]c": P r
    r = Empty: r = "a-c" Like "a[a-]c": P r
    r = Empty: r = "a]c" Like "a[]]c": P r
    r = Empty: r = "a[c" Like "a[[]c": P r
    r = Empty: r = "a*c" Like "a[*]c": P r
    r = Empty: r = "abc" Like "a[*]c": P r
    r = Empty: r = "a?c" Like "a[?]c": P r
    r = Empty: r = "a#c" Like "a[#]c": P r
    r = Empty: r = "" Like "": P r
    r = Empty: r = "" Like "*": P r
    r = Empty: r = "a" Like "": P r
    r = Empty: r = "abc" Like "[a-c][a-c][a-c]": P r
    r = Empty: r = "abc" Like "ABC": P r
    r = Empty: r = "abc" Like "[A-Z]bc": P r
    r = Empty: r = "a!c" Like "a[!!]c": P r
    r = Empty: r = "a!c" Like "a[a!]c": P r
    r = Empty: r = "abc" Like "a[]bc": P r
    r = Empty: r = "ac" Like "a[]c": P r
    r = Empty: r = "abc" Like "a[c-a]c": P r
    r = Empty: r = "abc" Like "[a": P r
    r = Empty: r = "[a" Like "[a": P r
    r = Empty: r = "abc" Like "a[b": P r
    r = Empty: r = "abc" Like "***c": P r
    r = Empty: r = "abcabc" Like "*b*c": P r
    r = Empty: r = "aäc" Like "a[a-z]c": P r
    r = Empty: r = "aäc" Like "aäc": P r
    r = Empty: r = "abc" Like "abc*": P r
    r = Empty: r = "abc" Like "?*": P r
    r = Empty: r = "abc" Like "*?*?*?*": P r
    r = Empty: r = "abc" Like "*?*?*?*?*": P r
    r = Empty: r = "a" & ChrW(10) & "b" Like "a?b": P r
    r = Empty: r = "a" & ChrW(10) & "b" Like "a*b": P r
    r = Empty: r = "]" Like "]": P r
    r = Empty: r = "a]" Like "a]": P r
    r = Empty: r = "a-" Like "a[!-]": P r
    r = Empty: r = "ab" Like "a[!-]": P r
    r = Empty: r = "5" Like "[0-9]": P r
    r = Empty: r = "a" Like "[]a]": P r
    r = Empty: r = "-" Like "[a-c-e]": P r
    r = Empty: r = "d" Like "[a-c-e]": P r
    r = Empty: r = "b" Like "[abc-]": P r
    r = Empty: r = "ab" Like "[a-c][!a-a]": P r
    r = Empty: r = "x" Like "[a-cx-z]": P r
    r = Empty: r = "aaaaaaaaaaaaaaaaaaaaaaaaaaaaab" Like "*a*a*a*a*a*a*c": P r
    Text_Like = Done()
End Function
Private Sub Statements_(ByVal which As Long, s As String)
    Dim t As String * 5, u As String
    Select Case which
        Case 1: Mid(s, 2, 2) = "XYZ"
        Case 2: Mid(s, 2) = "X"
        Case 3: Mid(s, 5) = "XYZ"
        Case 4: Mid(s, 7) = "X"
        Case 5: Mid(s, 0) = "X"
        Case 6: Mid(s, 2, 0) = "X"
        Case 7: Mid(s, 2, -1) = "X"
        Case 8: Mid$(s, 1, 10) = "0123456789"
        Case 9: MidB(s, 3, 2) = "X"
        Case 10: MidB(s, 2, 1) = ChrB(1)
        Case 11: LSet s = "XY"
        Case 12: RSet s = "XY"
        Case 13: LSet s = "XY34567890"
        Case 14: RSet s = "XY34567890"
        Case 15: t = "ab": s = "[" & t & "]"
        Case 16: t = "abcdefgh": s = "[" & t & "]"
        Case 17: s = CStr(Len(t)) & LenB(t) & Asc(t)
        Case 18: LSet t = "ab": s = "[" & t & "]"
        Case 19: RSet t = "ab": s = "[" & t & "]"
        Case 20: t = "ab": Mid(t, 2, 1) = "Q": s = "[" & t & "]"
        Case 21: t = "ab": s = (t = "ab") & (t = "ab   ") & ("ab   " = t)
        Case 22: t = "": s = "[" & t & "]" & Len(t)
        Case 23: t = "ab": u = t: s = Len(u) & "|" & Trim$(t) & "|"
        Case 24: LSet u = "abc": s = "[" & u & "]"
    End Select
End Sub

Public Function Text_Statements() As String
    Dim i As Long, s As String
    On Error Resume Next
    For i = 1 To 24
        s = "abcdef"
        Statements_ i, s
        P s
    Next
    Text_Statements = Done()
End Function
'== TextCompare
Option Explicit
Option Compare Text

Public Function Compare_Text() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = "a" = "A": P r
    r = Empty: r = "a" < "B": P r
    r = Empty: r = "ä" < "z": P r
    r = Empty: r = "ä" = "Ä": P r
    r = Empty: r = "ß" = "ss": P r
    r = Empty: r = "a" Like "A": P r
    r = Empty: r = "b" Like "[A-C]": P r
    r = Empty: r = "ä" Like "[a-c]": P r
    r = Empty: r = "Ä" Like "ä": P r
    r = Empty: r = "é" Like "[a-z]": P r
    r = Empty: r = "B" Like "[!a-c]": P r
    r = Empty: r = InStr("ABC", "b"): P r
    r = Empty: r = InStr(1, "ABC", "b", vbBinaryCompare): P r
    r = Empty: r = Replace("ABC", "b", "x"): P r
    r = Empty: r = StrComp("a", "A"): P r
    r = Empty: r = StrComp("a", "B"): P r
    r = Empty: r = Join(Split("axbXc", "x"), "|"): P r
    r = Empty: r = InStrRev("ABC", "b"): P r
    r = Empty: r = Join(Filter(Array("ABC", "x"), "b"), "|"): P r
    r = Empty: r = "a-b" < "ab": P r
    r = Empty: r = "_" < "a": P r
    r = Empty: r = "a" < "_": P r
    r = Empty: r = "a" <> "b": P r
    r = Empty: r = "É" = "é": P r
    r = Empty: r = "é" = "e": P r
    r = Empty: r = CVar("a") = CVar("A"): P r
    r = Empty: r = "1" < "a": P r
    r = Empty: r = "-" < "1": P r
    r = Empty: r = "a b" < "ab": P r
    r = Empty: r = "Z" > "a": P r
    r = Empty: r = ChrW$(65345) = "a": P r
    r = Empty: r = "" = "": P r
    r = Empty: r = "a" & Chr$(0) = "a": P r
    r = Empty: r = "ae" = "æ": P r
    r = Empty: r = "oe" < "œz": P r
    Compare_Text = Done()
End Function
Public Function Compare_Order() As String
    Dim a, i As Long, j As Long, t
    a = Array("a", "A", "b", "B", "ä", "Ä", "z", "Z", "ß", "ss", "s", "st", "1", "10", "2", " ", "_", "-", "'", "!", "é", "e", "f", "a-b", "ab", "a b", "a_b", "", "#", "$", "%", "&", "(", ")", "*", "+", ",", ".", "/", ":", ";", "<", "=", ">", "?", "@", "[", "\", "]", "^", "`", "{", "|", "}", "~", "§", "°", "µ", "²")
    For i = 1 To UBound(a)
        t = a(i)
        For j = i - 1 To 0 Step -1
            If a(j) <= t Then Exit For
            a(j + 1) = a(j)
        Next
        a(j + 1) = t
    Next
    For i = 0 To UBound(a)
        P a(i)
    Next
    Compare_Order = Done()
End Function
