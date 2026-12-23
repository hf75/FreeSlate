' Like, the cases of letters, and what the questions of 07 and 14 left open.
'== Questions
Option Explicit

Public Function Like_01() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = "abc" Like "a*": P r
    r = Empty: r = "abc" Like "*c": P r
    r = Empty: r = "abc" Like "a?c": P r
    r = Empty: r = "abc" Like "a??c": P r
    Like_01 = Done()
End Function

Public Function Like_02() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = "a1c" Like "a#c": P r
    r = Empty: r = "abc" Like "a#c": P r
    r = Empty: r = "abc" Like "a[a-c]c": P r
    r = Empty: r = "abc" Like "a[!a-c]c": P r
    Like_02 = Done()
End Function

Public Function Like_03() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = "a-c" Like "a[-a]c": P r
    r = Empty: r = "a-c" Like "a[a-]c": P r
    r = Empty: r = "a]c" Like "a[]]c": P r
    r = Empty: r = "a[c" Like "a[[]c": P r
    Like_03 = Done()
End Function

Public Function Like_04() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = "a*c" Like "a[*]c": P r
    r = Empty: r = "abc" Like "a[*]c": P r
    r = Empty: r = "a?c" Like "a[?]c": P r
    r = Empty: r = "a#c" Like "a[#]c": P r
    Like_04 = Done()
End Function

Public Function Like_05() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = "" Like "": P r
    r = Empty: r = "" Like "*": P r
    r = Empty: r = "a" Like "": P r
    r = Empty: r = "abc" Like "[a-c][a-c][a-c]": P r
    Like_05 = Done()
End Function

Public Function Like_06() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = "abc" Like "ABC": P r
    r = Empty: r = "abc" Like "[A-Z]bc": P r
    r = Empty: r = "a!c" Like "a[!!]c": P r
    r = Empty: r = "a!c" Like "a[a!]c": P r
    Like_06 = Done()
End Function

Public Function Like_07() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = "abc" Like "a[]bc": P r
    r = Empty: r = "ac" Like "a[]c": P r
    r = Empty: r = "abc" Like "a[c-a]c": P r
    r = Empty: r = "abc" Like "[a": P r
    Like_07 = Done()
End Function

Public Function Like_08() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = "[a" Like "[a": P r
    r = Empty: r = "abc" Like "a[b": P r
    r = Empty: r = "abc" Like "***c": P r
    r = Empty: r = "abcabc" Like "*b*c": P r
    Like_08 = Done()
End Function

Public Function Like_09() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = "aäc" Like "a[a-z]c": P r
    r = Empty: r = "aäc" Like "aäc": P r
    r = Empty: r = "abc" Like "abc*": P r
    r = Empty: r = "abc" Like "?*": P r
    Like_09 = Done()
End Function

Public Function Like_10() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = "abc" Like "*?*?*?*": P r
    r = Empty: r = "abc" Like "*?*?*?*?*": P r
    r = Empty: r = "a" & ChrW(10) & "b" Like "a?b": P r
    r = Empty: r = "a" & ChrW(10) & "b" Like "a*b": P r
    Like_10 = Done()
End Function

Public Function Like_11() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = "]" Like "]": P r
    r = Empty: r = "a]" Like "a]": P r
    r = Empty: r = "a-" Like "a[!-]": P r
    r = Empty: r = "ab" Like "a[!-]": P r
    Like_11 = Done()
End Function

Public Function Like_12() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = "5" Like "[0-9]": P r
    r = Empty: r = "a" Like "[]a]": P r
    r = Empty: r = "-" Like "[a-c-e]": P r
    r = Empty: r = "d" Like "[a-c-e]": P r
    Like_12 = Done()
End Function

Public Function Like_13() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = "b" Like "[abc-]": P r
    r = Empty: r = "ab" Like "[a-c][!a-a]": P r
    r = Empty: r = "x" Like "[a-cx-z]": P r
    r = Empty: r = "aaaaaaaaaaaaaaaaaaaaaaaaaaaaab" Like "*a*a*a*a*a*a*c": P r
    Like_13 = Done()
End Function
Private Function Runs(ByVal pattern As String) As String
    Dim c As Long, first As Long, s As String, hit As Boolean
    On Error Resume Next
    first = -1
    For c = 0 To 1024
        hit = False
        If c < 1024 Then hit = ChrW(c) Like pattern
        If Err.Number <> 0 Then Runs = "E" & Err.Number: Exit Function
        If hit Then
            If first < 0 Then first = c
        ElseIf first >= 0 Then
            s = s & " " & Hex(first): If c - 1 > first Then s = s & "-" & Hex(c - 1)
            first = -1
        End If
    Next
    Runs = s
End Function
Public Function Like_Ranges() As String
    Dim s As String, z As Variant
    For Each z In Array("[a-c]", "[A-C]", "[a-z]", "[A-Z]", "[0-9]", "#", "[!a-z]", "[ä-ü]", "[à-ý]", "[ -/]", "[a-C]", "[A-c]", "[Z-a]", "[" & ChrW(945) & "-" & ChrW(969) & "]", "[ß]", "ß", "[æ]", "[ae]", "a", "[a]", "?", "[!a]", "[" & ChrW(0) & "-" & ChrW(255) & "]", "[a-]", "[-a]", "[a-c-e]", "[!]", "[!!]", "k", "[k]", "[i]", ChrW(305), "ü", "[t-v]", "[z-ä]", "[ä-z]", "[s-t]", "[x-" & ChrW(382) & "]", "-", "[ -~]", "[!0-9a-z]")
        s = s & z & ":" & Runs(z) & vbLf
    Next
    Like_Ranges = s
End Function
Private Function B(ByVal a As String, ByVal pattern As String) As String
    On Error Resume Next
    B = IIf(a Like pattern, "1", "0") & " "
End Function
Public Function Like_Binary() As String
    Like_Binary = B("ß", "ss") & B("ss", "ß") & B("ß", "s?") & B("ß", "?") & B("ß", "??") & B(ChrW(230), "ae") & B(ChrW(230), "a?") & B("ae", ChrW(230)) & B(ChrW(339), "oe") & B(ChrW(254), "th") & B("ae", "[" & ChrW(230) & "]") & B("e" & ChrW(769), ChrW(233))
End Function
Public Function Like_RangesByText() As String
    Dim o As New Texts2
    Like_RangesByText = o.Ranges()
End Function
Public Function Like_ByText1() As String
    Dim o As New Texts2
    Like_ByText1 = o.Some(1)
End Function
Public Function Like_ByText2() As String
    Dim o As New Texts2
    Like_ByText2 = o.Some(2)
End Function
Public Function Like_ByText3() As String
    Dim o As New Texts2
    Like_ByText3 = o.Some(3)
End Function
Public Function Like_ByText4() As String
    Dim o As New Texts2
    Like_ByText4 = o.Some(4)
End Function
Public Function Like_ByText5() As String
    Dim o As New Texts2
    Like_ByText5 = o.Some(5)
End Function

' ---- Cases of letters: where a run of letters begins, where it ends, by how much and with which step
Private Function Cases(ByVal upper As Boolean) As String
    Dim c As Long, d As Long, last As Long, lastD As Long, first As Long, n As Long, s As String, z As String, by As Long
    last = -9
    For c = 0 To 65536
        d = 0
        If c < 65536 Then
            If upper Then z = UCase(ChrW(c)) Else z = LCase(ChrW(c))
            If Len(z) <> 1 Then s = s & Hex(c) & "?" & Len(z) & " " Else d = (AscW(z) And &HFFFF&) - c
        End If
        If c = 65536 Or d <> 0 Then
            If c < 65536 And d = lastD And (by = 0 And c - last <= 2 Or by > 0 And c - last = by) Then
                by = c - last: last = c
            Else
                If last >= 0 Then
                    s = s & Hex(first) & "-" & Hex(last) & "/" & by & ":" & lastD & " ": n = n + 1
                    If n Mod 16 = 0 Then s = s & vbLf
                End If
                first = c: last = c: lastD = d: by = 0
            End If
        End If
    Next
    Cases = s
End Function
Public Function Case_Upper() As String
    Case_Upper = Cases(True)
End Function
Public Function Case_Lower() As String
    Case_Lower = Cases(False)
End Function
Public Function Case_ByStrConv() As String
    Dim c As Variant, how As Variant, s As String, z As String
    For Each how In Array(vbUpperCase, vbLowerCase, vbProperCase)
        For Each c In Array(65, 97, 128, 131, 138, 154, 156, 159, 223, 228, 255, 256, 257, 304, 305, 339, 352, 353, 376, 402, 937, 969, 1046, 1078, 8364, 8482, 65345)
            z = StrConv("x" & ChrW(c) & " " & ChrW(c), how)
            s = s & Hex(c) & "=" & Hex(AscW(Mid(z, 2))) & "," & Hex(AscW(Mid(z, 4))) & " "
        Next
        s = s & vbLf
    Next
    Case_ByStrConv = s
End Function

' ---- Numbers and dates in texts, once more
Private Function Read(ByVal s As String) As Variant
    On Error Resume Next
    Read = CDbl(s)
    If Err.Number <> 0 Then Read = "E" & Err.Number
End Function
Private Function ReadDate(ByVal s As String) As Variant
    On Error Resume Next
    ReadDate = CDate(s)
    If Err.Number <> 0 Then ReadDate = "E" & Err.Number
End Function
Public Function Text_Powers() As String
    Dim s As Variant
    ' Not asked: "0e290" and "0e-290", of which Excel makes numbers that have nothing to do with 0
    For Each s In Array("0e0", "0e1", "0e2", "0e5", "0e10", "0e15", "0e16", "0e22", "0e23", "0e30", "0e50", "0e100", "0e200", "0,0e1", "0,0e5", "00e5", "0,000e3", "0,000e2", "0,000e5", "0e-1", "0e-5", "-0e5", "0e00", "0e+5", "0d5", "0e309", "0e310", "0e400", "0e1000", "0e4000", "0e4999", "0e5000", "0e9999", "0e10000", "0,0e400", "0,000001e310", "0,00000000000000000001e320", "1000e306", "0,0e99999", "1e308", "1e309", "0e-400", "0e-99999")
        P Read(s)
    Next
    For Each s In Array("€5€", "€5-", "€5€€", "5€ -", "-5€€", "5-€€", "1e5 €", "€", "€€", "5€ €", "5 -€", "(5)€€", "€(5)€", "+€5", "€ 5", "- € 5", "5€ 5")
        P Read(Replace(s, "€", ChrW(8364)))
    Next
    Text_Powers = Done()
End Function
Public Function Text_Blanks() As String
    Dim s As Variant, c As Variant
    For Each c In Array(9, 10, 11, 12, 13, 28, 32, 133, 160, 8192, 8203, 8239, 8288, 12288, 0)
        For Each s In Array("1.1.2000#", "#1.1.2000", "1.#1.2000", "1.1.2000#12:00", "12:00#1.1.2000", "1#1#2000", "12:00#PM", "12:#00")
            P ReadDate(Replace(s, "#", ChrW(c)))
        Next
        For Each s In Array("5#", "#5", "5#-", "-#5", "1#5", "5#e2")
            P Read(Replace(s, "#", ChrW(c)))
        Next
    Next
    Text_Blanks = Done()
End Function
'== Texts2 class
Option Compare Text

Private Function Runs(ByVal pattern As String) As String
    Dim c As Long, first As Long, s As String, hit As Boolean
    On Error Resume Next
    first = -1
    For c = 0 To 1024
        hit = False
        If c < 1024 Then hit = ChrW(c) Like pattern
        If Err.Number <> 0 Then Runs = "E" & Err.Number: Exit Function
        If hit Then
            If first < 0 Then first = c
        ElseIf first >= 0 Then
            s = s & " " & Hex(first): If c - 1 > first Then s = s & "-" & Hex(c - 1)
            first = -1
        End If
    Next
    Runs = s
End Function
Public Function Ranges() As String
    Dim s As String, z As Variant
    For Each z In Array("[a-c]", "[A-C]", "[a-z]", "[A-Z]", "[0-9]", "#", "[!a-z]", "[ä-ü]", "[à-ý]", "[ -/]", "[a-C]", "[A-c]", "[Z-a]", "[" & ChrW(945) & "-" & ChrW(969) & "]", "[ß]", "ß", "[æ]", "[ae]", "a", "[a]", "?", "[!a]", "[" & ChrW(0) & "-" & ChrW(255) & "]", "[a-]", "[-a]", "[a-c-e]", "[!]", "[!!]", "k", "[k]", "[i]", ChrW(305), "ü", "[t-v]", "[z-ä]", "[ä-z]", "[s-t]", "[x-" & ChrW(382) & "]", "-", "[ -~]", "[!0-9a-z]")
        s = s & z & ":" & Runs(z) & vbLf
    Next
    Ranges = s
End Function
Private Function L(ByVal a As String, ByVal b As String) As String
    On Error Resume Next
    L = IIf(a Like b, "1", "0")
    If Err.Number <> 0 Then L = "E" & Err.Number
    L = L & IIf(a = b, "=", "-") & " | "
End Function
Public Function Some(ByVal which As Long) As String
    Select Case which
        Case 1
            Some = Some & L("ß", "ss")
            Some = Some & L("ss", "ß")
            Some = Some & L("Straße", "STRASSE")
            Some = Some & L("ß", "s?")
            Some = Some & L("ß", "?")
            Some = Some & L("ß", "??")
            Some = Some & L("ß", "s*")
            Some = Some & L("ß", "[s]")
            Some = Some & L("ß", "[s]s")
            Some = Some & L("xß", "x*s")
            Some = Some & L("ss", "[ß]")
            Some = Some & L("ss", "?ß")
            Some = Some & L("sß", "ßs")
            Some = Some & L("ß", "[ß]")
            Some = Some & L("ß", "[ßs]")
            Some = Some & L("s", "[ß]")
            Some = Some & L("s", "[ßs]")
            Some = Some & L("sss", "[ß]s")
            Some = Some & L("ß", "[!x]")
            Some = Some & L("ß", "[!x][!x]")
            Some = Some & L("ß", "*")
            Some = Some & L("ß", "?*")
            Some = Some & L("ß", "*?")
            Some = Some & L("ß", "s")
            Some = Some & L(ChrW(7838), "ss")
            Some = Some & L("ß", "[r-t][r-t]")
        Case 2
            Some = Some & L("æ", "ae")
            Some = Some & L("ae", "æ")
            Some = Some & L("æ", "a?")
            Some = Some & L("æ", "?")
            Some = Some & L("æ", "[æ]")
            Some = Some & L("ae", "[æ]")
            Some = Some & L("Æ", "ae")
            Some = Some & L(ChrW(339), "oe")
            Some = Some & L("oe", ChrW(339))
            Some = Some & L(ChrW(338), "oe")
            Some = Some & L(ChrW(339), ChrW(338))
            Some = Some & L(ChrW(339), "o?")
            Some = Some & L(ChrW(339), "[o]e")
            Some = Some & L("oe", "[" & ChrW(339) & "]")
            Some = Some & L("þ", "th")
            Some = Some & L("th", "þ")
            Some = Some & L("Þ", "th")
            Some = Some & L("þ", "t?")
            Some = Some & L("ð", "d")
            Some = Some & L("ø", "o")
            Some = Some & L(ChrW(273), "d")
            Some = Some & L(ChrW(322), "l")
            Some = Some & L(ChrW(307), "ij")
            Some = Some & L(ChrW(64257), "fi")
            Some = Some & L(ChrW(454), "d" & ChrW(382))
            Some = Some & L(ChrW(8230), "...")
        Case 3
            Some = Some & L("a" & ChrW(0), "a")
            Some = Some & L("a", "a" & ChrW(0))
            Some = Some & L("a­b", "ab")
            Some = Some & L("ab", "a­b")
            Some = Some & L("a­b", "a?b")
            Some = Some & L("a-b", "ab")
            Some = Some & L("ab", "a-b")
            Some = Some & L("a'b", "ab")
            Some = Some & L(ChrW(65345), "a")
            Some = Some & L("a", ChrW(65345))
            Some = Some & L(ChrW(12354), ChrW(12450))
            Some = Some & L(ChrW(12450), ChrW(12354))
            Some = Some & L("é", "e")
            Some = Some & L("e", "é")
            Some = Some & L("e" & ChrW(769), "é")
            Some = Some & L("é", "e" & ChrW(769))
            Some = Some & L("e" & ChrW(769), "?")
            Some = Some & L("e" & ChrW(769), "e?")
            Some = Some & L("²", "2")
            Some = Some & L("½", "1")
            Some = Some & L("ä", "[ä]")
            Some = Some & L("Ä", "[ä]")
            Some = Some & L("ä", "[a]")
            Some = Some & L("K", ChrW(8490))
            Some = Some & L(ChrW(8490), "k")
            Some = Some & L("i", "I")
        Case 5
            Some = Some & L("ß", "[sß]")
            Some = Some & L("ßs", "[sß]s")
            Some = Some & L("sss", "[sß]s")
            Some = Some & L("sss", "[ßs]s")
            Some = Some & L("ß", "[!ß]")
            Some = Some & L("ss", "[!ß]")
            Some = Some & L("ss", "[!ß][!ß]")
            Some = Some & L("ss", "[!ß]s")
            Some = Some & L("ß", "[!æ]")
            Some = Some & L("ß", "[!æ][!æ]")
            Some = Some & L("ß", "[a-ß]")
            Some = Some & L("ß", "[ß-ü]")
            Some = Some & L("ä", "[ß-ü]")
            Some = Some & L("ä", "[a-ß]")
            Some = Some & L("t", "[ß-ü]")
            Some = Some & L("t", "[a-ß]")
            Some = Some & L("ßß", "*ß")
            Some = Some & L("ßß", "*s")
            Some = Some & L("ßß", "s*s")
            Some = Some & L("ßß", "???")
            Some = Some & L("ßß", "s???")
            Some = Some & L("ßß", "s?s")
            Some = Some & L("ßß", "s??")
            Some = Some & L("ß1", "?#")
            Some = Some & L("aß", "*?")
            Some = Some & L("ß", "?[s]")
        Case 4
            Some = Some & L(ChrW(305), "i")
            Some = Some & L("i", ChrW(305))
            Some = Some & L(ChrW(304), "i")
            Some = Some & L(ChrW(305), "I")
            Some = Some & L("", "")
            Some = Some & L("ab", "[a-b][b-a]")
            Some = Some & L("AB", "a*b*")
            Some = Some & L("aXbXc", "*x*x*")
            Some = Some & L("ÄÖ", "äö")
            Some = Some & L("ÿ", ChrW(376))
            Some = Some & L(ChrW(937), ChrW(969))
            Some = Some & L(ChrW(963), ChrW(962))
            Some = Some & L(ChrW(931), ChrW(962))
            Some = Some & L(ChrW(1046), ChrW(1078))
            Some = Some & L(ChrW(453), ChrW(454))
            Some = Some & L(ChrW(452), ChrW(454))
            Some = Some & L("Å", ChrW(8491))
            Some = Some & L("µ", ChrW(956))
            Some = Some & L(" ", " ")
            Some = Some & L(ChrW(8208), "-")
            Some = Some & L("a", "[A-Z]")
            Some = Some & L("Z", "[a-z]")
            Some = Some & L("ß", "[a-z]")
            Some = Some & L("ß", "[a-z][a-z]")
            Some = Some & L("æ", "[a-z]")
            Some = Some & L("æ", "#")
    End Select
End Function
