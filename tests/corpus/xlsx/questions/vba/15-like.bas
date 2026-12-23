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
    For Each z In Array("[a-c]", "[A-C]", "[a-z]", "[A-Z]", "[0-9]", "#", "[!a-z]", "[ä-ü]", "[à-ý]", "[ -/]", "[a-C]", "[A-c]", "[Z-a]", "[" & ChrW(945) & "-" & ChrW(969) & "]", "[ß]", "ß", "[æ]", "[ae]", "a", "[a]", "?", "[!a]", "[" & ChrW(0) & "-" & ChrW(255) & "]", "[a-]", "[-a]", "[a-c-e]", "[!]", "[!!]", "k", "[k]", "[i]", "ı", "ü", "[t-v]", "[z-ä]", "[ä-z]", "[s-t]", "[x-" & ChrW(382) & "]", "-", "[ -~]", "[!0-9a-z]")
        s = s & z & ":" & Runs(z) & vbLf
    Next
    Like_Ranges = s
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

' ---- Cases of letters: where a run of letters begins, where it ends, by how much and with which step
Private Function Cases(ByVal upper As Boolean) As String
    Dim c As Long, d As Long, last As Long, lastD As Long, first As Long, n As Long, s As String, z As String
    last = -9
    For c = 0 To 65536
        d = 0
        If c < 65536 Then
            If upper Then z = UCase(ChrW(c)) Else z = LCase(ChrW(c))
            If Len(z) <> 1 Then s = s & Hex(c) & "?" & Len(z) & " " Else d = (AscW(z) And &HFFFF&) - c
        End If
        If c = 65536 Or d <> 0 Then
            If c < 65536 And c - last <= 2 And d = lastD Then
                last = c
            Else
                If last >= 0 Then
                    s = s & Hex(first) & "-" & Hex(last) & ":" & lastD & " ": n = n + 1
                    If n Mod 16 = 0 Then s = s & vbLf
                End If
                first = c: last = c: lastD = d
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
Public Function Case_Proper() As String
    Dim c As Long, s As String, z As String, n As Long
    For c = 128 To 65535
        z = StrConv(ChrW(c), vbProperCase)
        If z <> UCase(ChrW(c)) Then s = s & Hex(c) & "=" & Hex(AscW(z)) & " ": n = n + 1: If n Mod 32 = 0 Then s = s & vbLf
        If n > 600 Then Exit For
    Next
    Case_Proper = s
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
    For Each s In Array("0e300", "0e307", "0e308", "0e309", "0e310", "0e400", "0e1000", "0e4000", "0e4999", "0e5000", "0e9999", "0e10000", "0,0e400", "0,000001e310", "0,00000000000000000001e320", "1000e306", "0,0e99999", "1e308", "1e309", "0e-400", "0e-99999")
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
    For Each z In Array("[a-c]", "[A-C]", "[a-z]", "[A-Z]", "[0-9]", "#", "[!a-z]", "[ä-ü]", "[à-ý]", "[ -/]", "[a-C]", "[A-c]", "[Z-a]", "[" & ChrW(945) & "-" & ChrW(969) & "]", "[ß]", "ß", "[æ]", "[ae]", "a", "[a]", "?", "[!a]", "[" & ChrW(0) & "-" & ChrW(255) & "]", "[a-]", "[-a]", "[a-c-e]", "[!]", "[!!]", "k", "[k]", "[i]", "ı", "ü", "[t-v]", "[z-ä]", "[ä-z]", "[s-t]", "[x-" & ChrW(382) & "]", "-", "[ -~]", "[!0-9a-z]")
        s = s & z & ":" & Runs(z) & vbLf
    Next
    Ranges = s
End Function
Private Function L(ByVal a As String, ByVal b As String) As String
    On Error Resume Next
    L = IIf(a Like b, "1", "0")
    If Err.Number <> 0 Then L = "E" & Err.Number
    L = L & IIf(a = b, "=", "-") & " "
End Function
Public Function Some(ByVal which As Long) As String
    Dim ae As String, sh As String, wide As String, hi As String, ka As String, acute As String, soft As String
    ae = ChrW(230): sh = ChrW(173): wide = ChrW(65345): hi = ChrW(12354): ka = ChrW(12450): acute = "e" & ChrW(769): soft = "a" & sh & "b"
    Select Case which
        Case 1: Some = L("ß", "ss") & L("ss", "ß") & L("Straße", "STRASSE") & L("ß", "s?") & L("ß", "?") & L("ß", "??") & L("ß", "s*") & L("ß", "[s]") & L("ß", "[s]s") & L("xß", "x*s") & L("ss", "[ß]") & L("ss", "?ß") & L("sß", "ßs")
        Case 2: Some = L(ae, "ae") & L("ae", ae) & L(ae, "a?") & L(ae, "?") & L("a" & Chr$(0), "a") & L("a", "a" & Chr$(0)) & L(soft, "ab") & L("ab", soft) & L(soft, "a?b") & L("a-b", "ab") & L("ab", "a-b") & L("a'b", "ab")
        Case 3: Some = L(wide, "a") & L("a", wide) & L(hi, ka) & L(ka, hi) & L("é", "e") & L("e", "é") & L(acute, "é") & L("é", acute) & L(acute, "?") & L(acute, "e?") & L(acute, "??") & L("²", "2") & L("½", "1")
        Case 4: Some = L("ä", "[ä]") & L("Ä", "[ä]") & L("ä", "[a]") & L("K", ChrW(8490)) & L("i", "I") & L("ı", "i") & L("", "") & L("ab", "[a-b][b-a]") & L("AB", "a*b*") & L("aXbXc", "*x*x*") & L("ÄÖ", "äö") & L("ÿ", ChrW(376)) & L("œ", "oe") & L("þ", "th")
    End Select
End Function
