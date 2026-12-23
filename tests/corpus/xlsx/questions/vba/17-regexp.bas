' Regular expressions of VBScript: what is refused and how, characters, repetitions, groups, replacing.
'== Questions
Option Explicit
Private Function Found(ByVal pattern As String, ByVal s As String, Optional ByVal flags As String = "g") As String
    Dim r As Object, all As Object, m As Object, x As Variant, i As Long
    On Error Resume Next
    Set r = CreateObject("VBScript.RegExp")
    r.pattern = pattern: r.Global = InStr(flags, "g") > 0: r.IgnoreCase = InStr(flags, "i") > 0: r.MultiLine = InStr(flags, "m") > 0
    Set all = r.Execute(s)
    If Err.Number <> 0 Then Found = "E" & Err.Number: Exit Function
    For Each m In all
        Found = Found & m.FirstIndex & "+" & m.Length & "<" & m.Value & ">"
        For i = 0 To m.SubMatches.Count - 1: x = m.SubMatches(i): Found = Found & IIf(IsEmpty(x), "(-)", "(" & x & ")"): Next
    Next
End Function
Private Function Changed(ByVal pattern As String, ByVal s As String, ByVal by As String, Optional ByVal flags As String = "g") As String
    Dim r As Object
    On Error Resume Next
    Set r = CreateObject("VBScript.RegExp")
    r.pattern = pattern: r.Global = InStr(flags, "g") > 0: r.IgnoreCase = InStr(flags, "i") > 0: r.MultiLine = InStr(flags, "m") > 0
    Changed = r.Replace(s, by)
    If Err.Number <> 0 Then Changed = "E" & Err.Number
End Function
' The codes a pattern of one character finds, among all of them.
Private Function Codes(ByVal pattern As String, Optional ByVal flags As String = "") As String
    Static all As String
    Dim r As Object, m As Object, i As Long, last As Long, first As Long, b() As Byte
    On Error Resume Next
    If all = "" Then
        ReDim b(131071): For i = 0 To 65535: b(2 * i) = i And 255: b(2 * i + 1) = i \ 256: Next
        all = b
    End If
    Set r = CreateObject("VBScript.RegExp"): r.pattern = pattern: r.Global = True: r.IgnoreCase = InStr(flags, "i") > 0
    If Not r.Test("") Then
        If Err.Number <> 0 Then Codes = "E" & Err.Number: Exit Function
    End If
    last = -2: first = -2
    If InStr(flags, "s") > 0 Then all = Left$(all, 256)
    For Each m In r.Execute(all)
        If m.FirstIndex <> last + 1 Then
            If first >= 0 Then Codes = Codes & Hex$(first) & IIf(last > first, "-" & Hex$(last), "") & " "
            first = m.FirstIndex
        End If
        last = m.FirstIndex
        If Len(Codes) > 2000 Then Exit For
    Next
    If first >= 0 Then Codes = Codes & Hex$(first) & IIf(last > first, "-" & Hex$(last), "")
    If Len(all) = 256 Then all = ""
End Function

Public Function Ask_Refused1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("*", "a"): P r
    r = Empty: r = Found("+", "a"): P r
    r = Empty: r = Found("?", "a"): P r
    r = Empty: r = Found("a**", "a"): P r
    r = Empty: r = Found("a+*", "a"): P r
    r = Empty: r = Found("a?+", "a"): P r
    r = Empty: r = Found("a*?*", "a"): P r
    r = Empty: r = Found("a???", "a"): P r
    r = Empty: r = Found("a|*", "a"): P r
    r = Empty: r = Found("(*a)", "a"): P r
    r = Empty: r = Found("(?:*)", "a"): P r
    r = Empty: r = Found("(|*)", "a"): P r
    r = Empty: r = Found("^*", "a"): P r
    r = Empty: r = Found("$*", "a"): P r
    r = Empty: r = Found("$+", "a"): P r
    r = Empty: r = Found("^?", "a"): P r
    r = Empty: r = Found("\b+", "a"): P r
    r = Empty: r = Found("\B*", "a"): P r
    r = Empty: r = Found("^{2}", "a"): P r
    r = Empty: r = Found("${2}", "a"): P r
    r = Empty: r = Found("\b{2}", "a"): P r
    r = Empty: r = Found("(", "a"): P r
    r = Empty: r = Found("(a", "a"): P r
    r = Empty: r = Found("a)", "a"): P r
    r = Empty: r = Found(")", "a"): P r
    r = Empty: r = Found("(a))", "a"): P r
    r = Empty: r = Found("((a)", "a"): P r
    r = Empty: r = Found("(?", "a"): P r
    r = Empty: r = Found("(?:", "a"): P r
    r = Empty: r = Found("(?=", "a"): P r
    r = Empty: r = Found("(?!", "a"): P r
    r = Empty: r = Found("(?:a", "a"): P r
    r = Empty: r = Found("(?=a", "a"): P r
    r = Empty: r = Found("(?!a", "a"): P r
    r = Empty: r = Found("(?i)a", "a"): P r
    r = Empty: r = Found("(?>a)", "a"): P r
    r = Empty: r = Found("(?#c)a", "a"): P r
    r = Empty: r = Found("(?a)", "a"): P r
    r = Empty: r = Found("(?<=a)b", "a"): P r
    r = Empty: r = Found("(?<!a)b", "a"): P r
    Ask_Refused1 = Done()
End Function

Public Function Ask_Refused2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("(?<n>a)", "a"): P r
    r = Empty: r = Found("(?*)", "a"): P r
    r = Empty: r = Found("(?)", "a"): P r
    r = Empty: r = Found("(?:)", "a"): P r
    r = Empty: r = Found("(?=)", "a"): P r
    r = Empty: r = Found("(?!)", "a"): P r
    r = Empty: r = Found("[", "a"): P r
    r = Empty: r = Found("[a", "a"): P r
    r = Empty: r = Found("[]", "a"): P r
    r = Empty: r = Found("[^]", "a"): P r
    r = Empty: r = Found("[^", "a"): P r
    r = Empty: r = Found("[a-", "a"): P r
    r = Empty: r = Found("[a-b", "a"): P r
    r = Empty: r = Found("[b-a]", "a"): P r
    r = Empty: r = Found("[a-\d]", "a"): P r
    r = Empty: r = Found("[\d-\w]", "a"): P r
    r = Empty: r = Found("[z-\d]", "a"): P r
    r = Empty: r = Found("[\x62-\x61]", "a"): P r
    r = Empty: r = Found("[a", "a"): P r
    r = Empty: r = Found("[a\", "a"): P r
    r = Empty: r = Found("[\", "a"): P r
    r = Empty: r = Found("\", "a"): P r
    r = Empty: r = Found("a\", "a"): P r
    r = Empty: r = Found("(\", "a"): P r
    r = Empty: r = Found("a{3,2}", "a"): P r
    r = Empty: r = Found("a{2,1}?", "a"): P r
    r = Empty: r = Found("(a){3,2}", "a"): P r
    r = Empty: r = Found("{3,2}", "a"): P r
    r = Empty: r = Found("a{4294967295,1}", "a"): P r
    r = Empty: r = Found("a{99999999999,1}", "a"): P r
    Ask_Refused2 = Done()
End Function

Public Function Ask_Braces1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("{", "{"): P r
    r = Empty: r = Found("}", "}"): P r
    r = Empty: r = Found("{2}", "{2}"): P r
    r = Empty: r = Found("{2}a", "{2}a"): P r
    r = Empty: r = Found("a|{2}", "{2}"): P r
    r = Empty: r = Found("({2})", "{2}"): P r
    r = Empty: r = Found("(?:{2})", "{2}"): P r
    r = Empty: r = Found("a{", "a{"): P r
    r = Empty: r = Found("a{2", "a{2"): P r
    r = Empty: r = Found("a{2,", "a{2,"): P r
    r = Empty: r = Found("a{,2}", "a{,2}"): P r
    r = Empty: r = Found("a{}", "a{}"): P r
    r = Empty: r = Found("a{ 2}", "a{ 2}"): P r
    r = Empty: r = Found("a{2 }", "a{2 }"): P r
    r = Empty: r = Found("a{2, 3}", "a{2, 3}"): P r
    r = Empty: r = Found("a{-1}", "a{-1}"): P r
    r = Empty: r = Found("a{+1}", "a{+1}"): P r
    r = Empty: r = Found("a{0002}", "aaaa"): P r
    r = Empty: r = Found("a{2}{", "aa{"): P r
    r = Empty: r = Found("a{b}{2}", "a{b}}"): P r
    r = Empty: r = Found("a{1,2}{2}", "aaaaa"): P r
    r = Empty: r = Found("a{2}{3}", "aaaaaaa"): P r
    r = Empty: r = Found("a{1}*", "aaa"): P r
    r = Empty: r = Found("a{2}+", "aaaaa"): P r
    r = Empty: r = Found("a{2}?", "aaaaa"): P r
    r = Empty: r = Found("a{2}?{2}", "aaaaa"): P r
    r = Empty: r = Found("a{2}??", "aaaaa"): P r
    r = Empty: r = Found("a*{2}", "aaa"): P r
    r = Empty: r = Found("a+{2}", "aaa"): P r
    r = Empty: r = Found("a?{2}", "aaa"): P r
    r = Empty: r = Found("a*?{2}", "aaa"): P r
    r = Empty: r = Found("a{0}", "a"): P r
    r = Empty: r = Found("a{0,0}b", "ab"): P r
    r = Empty: r = Found("a{0}{2}b", "ab"): P r
    r = Empty: r = Found("(a){0}b", "ab"): P r
    r = Empty: r = Found("(a){0,1}b", "ab"): P r
    r = Empty: r = Found("(a){0}\1b", "ab"): P r
    r = Empty: r = Found("a{1,}", "aaa"): P r
    r = Empty: r = Found("a{0,}", "aa"): P r
    r = Empty: r = Found("a{4294967297}", "aa"): P r
    Ask_Braces1 = Done()
End Function

Public Function Ask_Braces2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("a{4294967296,}", "aa"): P r
    r = Empty: r = Found("a{1,4294967296}", "aaa"): P r
    r = Empty: r = Found("a{1,4294967297}", "aaa"): P r
    r = Empty: r = Found("a{0,99999999999999999999}", "aa"): P r
    r = Empty: r = Found("a{65536}", "aa"): P r
    r = Empty: r = Found("a{0,65536}", "aa"): P r
    r = Empty: r = Found("a{0,65537}", "aa"): P r
    Ask_Braces2 = Done()
End Function

Public Function Codes_All1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Codes("."): P r
    r = Empty: r = Codes("\s"): P r
    r = Empty: r = Codes("\d"): P r
    r = Empty: r = Codes("\w"): P r
    r = Empty: r = Codes("\w", "i"): P r
    r = Empty: r = Codes("[^\W]"): P r
    r = Empty: r = Codes("[^\S]"): P r
    r = Empty: r = Codes("\c", "s"): P r
    r = Empty: r = Codes("\c1", "s"): P r
    r = Empty: r = Codes("\cA"): P r
    r = Empty: r = Codes("\ca"): P r
    r = Empty: r = Codes("\cZ"): P r
    r = Empty: r = Codes("\cz"): P r
    r = Empty: r = Codes("\c[", "s"): P r
    r = Empty: r = Codes("\c\\", "s"): P r
    r = Empty: r = Codes("\c_", "s"): P r
    r = Empty: r = Codes("\c ", "s"): P r
    r = Empty: r = Codes("\cä", "s"): P r
    r = Empty: r = Codes("[\c]", "s"): P r
    r = Empty: r = Codes("[\c1]", "s"): P r
    r = Empty: r = Codes("[\ca]", "s"): P r
    r = Empty: r = Codes("[\c_]", "s"): P r
    r = Empty: r = Codes("[\c\]]", "s"): P r
    r = Empty: r = Codes("(\c)", "s"): P r
    r = Empty: r = Codes("\x", "s"): P r
    r = Empty: r = Codes("\xg", "s"): P r
    r = Empty: r = Codes("\xFF", "s"): P r
    r = Empty: r = Codes("\xff", "s"): P r
    r = Empty: r = Codes("\u", "s"): P r
    r = Empty: r = Codes("\uFFFF"): P r
    Codes_All1 = Done()
End Function

Public Function Codes_All2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Codes("\ud800"): P r
    r = Empty: r = Codes("\8", "s"): P r
    r = Empty: r = Codes("\9", "s"): P r
    r = Empty: r = Codes("\1", "s"): P r
    r = Empty: r = Codes("\18", "s"): P r
    r = Empty: r = Codes("\12", "s"): P r
    r = Empty: r = Codes("\123", "s"): P r
    r = Empty: r = Codes("\377", "s"): P r
    r = Empty: r = Codes("\400", "s"): P r
    r = Empty: r = Codes("\777", "s"): P r
    r = Empty: r = Codes("\0", "s"): P r
    r = Empty: r = Codes("\00", "s"): P r
    r = Empty: r = Codes("\000", "s"): P r
    r = Empty: r = Codes("\0101", "s"): P r
    r = Empty: r = Codes("[\400]", "s"): P r
    r = Empty: r = Codes("[\18]", "s"): P r
    r = Empty: r = Codes("[\12]", "s"): P r
    r = Empty: r = Codes("[\0]", "s"): P r
    r = Empty: r = Codes("[\x4]", "s"): P r
    r = Empty: r = Codes("[\xg]", "s"): P r
    r = Empty: r = Codes("[\u41]", "s"): P r
    r = Empty: r = Codes("[\u004g]", "s"): P r
    r = Empty: r = Codes("[a-c-e]", "s"): P r
    r = Empty: r = Codes("[]-a]", "s"): P r
    r = Empty: r = Codes("[^]-a]", "s"): P r
    r = Empty: r = Codes("[\]-a]", "s"): P r
    r = Empty: r = Codes("[+--]", "s"): P r
    r = Empty: r = Codes("[a--]", "s"): P r
    r = Empty: r = Codes("[---]", "s"): P r
    r = Empty: r = Codes("[--a]", "s"): P r
    Codes_All2 = Done()
End Function

Public Function Codes_All3() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Codes("[\d-z]", "s"): P r
    r = Empty: r = Codes("[z\d-]", "s"): P r
    r = Empty: r = Codes("[\s-a]", "s"): P r
    r = Empty: r = Codes("[[:alpha:]]", "s"): P r
    r = Empty: r = Codes("[[:digit:]", "s"): P r
    r = Empty: r = Codes("[a-z&&[^b]]", "s"): P r
    r = Empty: r = Codes("[.*+?(){}|/]", "s"): P r
    r = Empty: r = Codes("[\.\*\-]", "s"): P r
    r = Empty: r = Codes("[\t\n\v\f\r\b]", "s"): P r
    r = Empty: r = Codes("[\e\a\q\z]", "s"): P r
    r = Empty: r = Codes("\t", "s"): P r
    r = Empty: r = Codes("\v", "s"): P r
    r = Empty: r = Codes("\f", "s"): P r
    r = Empty: r = Codes("[^\x00-\x7F]", "s"): P r
    r = Empty: r = Codes("[^\0-\uFFFF]", "s"): P r
    r = Empty: r = Codes("a", "is"): P r
    r = Empty: r = Codes("Z", "is"): P r
    r = Empty: r = Codes("ß", "i"): P r
    r = Empty: r = Codes("ä", "i"): P r
    r = Empty: r = Codes("Ä", "i"): P r
    r = Empty: r = Codes("ÿ", "i"): P r
    r = Empty: r = Codes("µ", "i"): P r
    r = Empty: r = Codes("i", "i"): P r
    r = Empty: r = Codes("I", "i"): P r
    r = Empty: r = Codes("k", "i"): P r
    r = Empty: r = Codes("K", "i"): P r
    r = Empty: r = Codes("s", "i"): P r
    r = Empty: r = Codes("S", "i"): P r
    r = Empty: r = Codes("å", "i"): P r
    r = Empty: r = Codes("[a-z]", "i"): P r
    Codes_All3 = Done()
End Function

Public Function Codes_All4() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Codes("[A-Z]", "i"): P r
    r = Empty: r = Codes("[^a-z]", "is"): P r
    r = Empty: r = Codes("[à-ý]", "i"): P r
    r = Empty: r = Codes("[k]", "i"): P r
    r = Empty: r = Codes("[^k]", "is"): P r
    r = Empty: r = Codes("[Z-a]", "is"): P r
    r = Empty: r = Codes("[_-a]", "is"): P r
    r = Empty: r = Codes("[\x00-Z]", "is"): P r
    r = Empty: r = Codes(ChrW(963), "i"): P r
    r = Empty: r = Codes(ChrW(962), "i"): P r
    r = Empty: r = Codes(ChrW(931), "i"): P r
    r = Empty: r = Codes(ChrW(305), "i"): P r
    r = Empty: r = Codes(ChrW(304), "i"): P r
    r = Empty: r = Codes(ChrW(453), "i"): P r
    r = Empty: r = Codes(ChrW(969), "i"): P r
    r = Empty: r = Codes(ChrW(937), "i"): P r
    r = Empty: r = Codes(ChrW(1103), "i"): P r
    r = Empty: r = Codes("[" & ChrW(945) & "-" & ChrW(969) & "]", "i"): P r
    r = Empty: r = Codes(ChrW(8563), "i"): P r
    r = Empty: r = Codes(ChrW(9424), "i"): P r
    r = Empty: r = Codes(ChrW(65345), "i"): P r
    r = Empty: r = Codes(ChrW(383), "i"): P r
    r = Empty: r = Codes(ChrW(7838), "i"): P r
    r = Empty: r = Codes(ChrW(8115), "i"): P r
    r = Empty: r = Codes(ChrW(4304), "i"): P r
    r = Empty: r = Codes(ChrW(4256), "i"): P r
    Codes_All4 = Done()
End Function

Public Function Ask_Groups1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("(a)\1", "aa"): P r
    r = Empty: r = Found("(a)\10", "aa0"): P r
    r = Empty: r = Found("(a)\10", "a" & ChrW(8)): P r
    r = Empty: r = Found("(a)\18", "aa8"): P r
    r = Empty: r = Found("(a)\11", "aa1"): P r
    r = Empty: r = Found("(a)\11", "a" & ChrW(9)): P r
    r = Empty: r = Found("(a)\01", "a" & ChrW(1)): P r
    r = Empty: r = Found("(a)\08", "a" & ChrW(0) & "8"): P r
    r = Empty: r = Found("(a)\12", "aa2"): P r
    r = Empty: r = Found("(a)\12", "a" & ChrW(10)): P r
    r = Empty: r = Found("(a)\100", "aa00"): P r
    r = Empty: r = Found("(a)\100", "a@"): P r
    r = Empty: r = Found("(a)\8", "a8"): P r
    r = Empty: r = Found("(a)\9", "a9"): P r
    r = Empty: r = Found("(a)\81", "a81"): P r
    r = Empty: r = Found("(a)\2(b)", "a" & ChrW(2) & "b"): P r
    r = Empty: r = Found("(a\1)", "aa"): P r
    r = Empty: r = Found("(a\1)", "a" & ChrW(1)): P r
    r = Empty: r = Found("(a\1b)", "ab"): P r
    r = Empty: r = Found("(a\1?){2}", "aaaa"): P r
    r = Empty: r = Found("(?:(a)|b)\1", "ab"): P r
    r = Empty: r = Found("(a)|\1b", "b"): P r
    r = Empty: r = Found("(a)?\1b", "b"): P r
    r = Empty: r = Found("(a)?b\1", "aba"): P r
    r = Empty: r = Found("((a)|b)*\2", "abaa"): P r
    r = Empty: r = Found("(a)(b)(c)(d)(e)(f)(g)(h)(i)(j)\11", "abcdefghija1"): P r
    r = Empty: r = Found("(a)(b)(c)(d)(e)(f)(g)(h)(i)(j)\100", "abcdefghijj0"): P r
    r = Empty: r = Found("[\1](a)", ChrW(1) & "a"): P r
    r = Empty: r = Found("(a)[\1]", "a" & ChrW(1)): P r
    r = Empty: r = Found("(a)[\1]", "aa"): P r
    r = Empty: r = Found("(A)\1", "Aa"): P r
    r = Empty: r = Found("(\w)\1", "aAbb"): P r
    r = Empty: r = Found("(..)\1", "abab"): P r
    r = Empty: r = Found("(a*)\1", "aaa"): P r
    r = Empty: r = Found("(a*)\1b", "aaab"): P r
    r = Empty: r = Found("(a+)\1", "aaaa"): P r
    r = Empty: r = Found("((a)(b))\3", "abb"): P r
    r = Empty: r = Found("(?:(?:(a)))\1", "aa"): P r
    r = Empty: r = Found("(?=(a))\1", "a"): P r
    r = Empty: r = Found("(?!(a))\1b", "b"): P r
    Ask_Groups1 = Done()
End Function

Public Function Ask_Groups2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("(?!(a)b)a", "aab"): P r
    r = Empty: r = Found("(?=(a|ab))ab", "ab"): P r
    r = Empty: r = Found("(?=(a*?))\1b", "aab"): P r
    r = Empty: r = Found("(?=(a*))\1a", "aaa"): P r
    r = Empty: r = Found("((?=(a))b|a)", "a"): P r
    r = Empty: r = Found("(?=a)?b", "b"): P r
    r = Empty: r = Found("(?!a)*b", "ab"): P r
    r = Empty: r = Found("(?=(a))?b", "ab"): P r
    r = Empty: r = Found("(?=(a))*a", "aa"): P r
    r = Empty: r = Found("(?=a){2}a", "a"): P r
    r = Empty: r = Found("(?!a){2}b", "b"): P r
    r = Empty: r = Found("(?=a)+a", "a"): P r
    Ask_Groups2 = Done()
End Function

Public Function Ask_Kept1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("(?:(a)c|ab)", "ab"): P r
    r = Empty: r = Found("((a)c|ab)", "ab"): P r
    r = Empty: r = Found("(a)c|ab", "ab"): P r
    r = Empty: r = Found("(?:(a)b)?ac", "ac"): P r
    r = Empty: r = Found("(?:(a)b)??ac", "ac"): P r
    r = Empty: r = Found("(?:(\w)b)*ac", "xbac"): P r
    r = Empty: r = Found("(?:(\w)b)*?ac", "xbac"): P r
    r = Empty: r = Found("(?:(\w)b)+ac", "xbac"): P r
    r = Empty: r = Found("(?:(\w)b){1,2}ac", "xbac"): P r
    r = Empty: r = Found("((a)|ab)c", "abc"): P r
    r = Empty: r = Found("(a)?ab", "ab"): P r
    r = Empty: r = Found("(a)*ab", "aab"): P r
    r = Empty: r = Found("(a)*ab", "ab"): P r
    r = Empty: r = Found("(a)??ab", "ab"): P r
    r = Empty: r = Found("(a|b)*bc", "abc"): P r
    r = Empty: r = Found("(a+)*ab", "aab"): P r
    r = Empty: r = Found("(?=(b)?)b", "b"): P r
    r = Empty: r = Found("(?=(b)*)b", "b"): P r
    r = Empty: r = Found("(?=(b)+)b", "b"): P r
    r = Empty: r = Found("(?=(b){1})b", "b"): P r
    r = Empty: r = Found("(?=(b){2})b", "bb"): P r
    r = Empty: r = Found("(?=(b)??)b", "b"): P r
    r = Empty: r = Found("(?=(b)*?)b", "b"): P r
    r = Empty: r = Found("(?=(b)+?)b", "b"): P r
    r = Empty: r = Found("(?=(?:(b)))b", "b"): P r
    r = Empty: r = Found("(?=(?:(b))?)b", "b"): P r
    r = Empty: r = Found("(?=(a)(b)?)ab", "ab"): P r
    r = Empty: r = Found("(?=(a)(b)?(c)?)ab", "abc"): P r
    r = Empty: r = Found("(?=(a)|(b))ab", "ab"): P r
    r = Empty: r = Found("(?=(?:(a)|(b))*)ab", "ab"): P r
    r = Empty: r = Found("(?=(a(b)?)*)ab", "abab"): P r
    r = Empty: r = Found("(?=(a(b)))ab", "ab"): P r
    r = Empty: r = Found("(?=((b)?a)*)ba", "bab"): P r
    r = Empty: r = Found("(?:(?=(a))b|a)", "a"): P r
    r = Empty: r = Found("(?=(a))b|a", "a"): P r
    r = Empty: r = Found("(?:(?=(a))ab|ac)", "ac"): P r
    r = Empty: r = Found("((?=(a)(b)?)c|a)", "ab"): P r
    r = Empty: r = Found("((?=(a))(a)b|a)", "a"): P r
    r = Empty: r = Found("(?:(?=(a))b)?a", "a"): P r
    r = Empty: r = Found("(?:(?=(a))b)*a", "a"): P r
    Ask_Kept1 = Done()
End Function

Public Function Ask_Kept2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("(?:(?=(a))b)??a", "a"): P r
    r = Empty: r = Found("(?:(?!(a)b)c|a)", "a"): P r
    r = Empty: r = Found("(?:(?!(a)b)a|a)", "ac"): P r
    r = Empty: r = Found("(?!(a)b)", "ab"): P r
    r = Empty: r = Found("(?!(b))a(?!(c))", "ab"): P r
    r = Empty: r = Found("(?=(a(?=(b))))ab", "ab"): P r
    r = Empty: r = Found("(?=(?=(a))a(?=(b)))ab", "ab"): P r
    r = Empty: r = Found("(?=(a))(?=\1(b))ab", "ab"): P r
    r = Empty: r = Found("(?:(a)(b)|ab)c", "abc"): P r
    r = Empty: r = Found("(?:(a)(b)|ab)", "abc"): P r
    r = Empty: r = Found("(?:(a)(b)d|abc)", "abc"): P r
    r = Empty: r = Found("(?:(a)(?:(b)d|b)|x)c", "abc"): P r
    r = Empty: r = Found("(?:(a)(?:(b)d|b))+c", "abc"): P r
    r = Empty: r = Found("(?:(a)|(b)d|(b))+c", "abc"): P r
    r = Empty: r = Found("(?:(a)x|(a)(b)x|(a)(b)(c))", "abc"): P r
    r = Empty: r = Found("(\w)(?:(\w)x|\w\1)", "aba"): P r
    r = Empty: r = Found("(?:(\w)(\w)\1|\w\w\w)", "abc"): P r
    r = Empty: r = Found("(?:(\w)\1|(\w)\w)", "ab"): P r
    r = Empty: r = Found("(\w)+\1c", "aabbc"): P r
    r = Empty: r = Found("(\w)+?\1c", "aabbc"): P r
    r = Empty: r = Found("(\w)*\1c", "abbc"): P r
    r = Empty: r = Found("a{1}?", "b"): P r
    r = Empty: r = Found("a{1}?", "aa"): P r
    r = Empty: r = Found("a{1}??", "aa"): P r
    r = Empty: r = Found("a{1,1}*", "aa"): P r
    r = Empty: r = Found("a{1,1}{2}", "aa"): P r
    r = Empty: r = Found("(a){1}", "a"): P r
    r = Empty: r = Found("(a){1}*", "aa"): P r
    r = Empty: r = Found("^{1}a", "a"): P r
    r = Empty: r = Found("\b{1}a", "a"): P r
    r = Empty: r = Found("{1}", "a"): P r
    r = Empty: r = Found("(?:a|{1})", "a"): P r
    r = Empty: r = Found("a?{1}", "a"): P r
    r = Empty: r = Found("a{1}{1}{1}", "aa"): P r
    r = Empty: r = Found("a*{1}", "aa"): P r
    r = Empty: r = Found("a{0,1}", "aa"): P r
    r = Empty: r = Found("a{0,1}{2}", "aa"): P r
    Ask_Kept2 = Done()
End Function

Public Function Ask_Look1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("(?=(a))(?:(a)b|a)", "a"): P r
    r = Empty: r = Found("(?=(a))(a)?ab", "ab"): P r
    r = Empty: r = Found("(?=(a))(?:(a)b)*a", "a"): P r
    r = Empty: r = Found("(?:(?=(a))a?b|a)", "a"): P r
    r = Empty: r = Found("(?=(a))(\w)*?b", "aab"): P r
    r = Empty: r = Found("(?=(a))(\w)*b", "aab"): P r
    r = Empty: r = Found("(?=(a))(a)(?:(b)c|b)", "ab"): P r
    r = Empty: r = Found("(?=(a))(?:b|a)", "a"): P r
    r = Empty: r = Found("(x)?(?=(a))(?:(a)b|a)", "xa"): P r
    r = Empty: r = Found("(?=(a))(?=(a)b|a)a", "a"): P r
    r = Empty: r = Found("(?=(a))(?=(a)b|(a))a", "a"): P r
    r = Empty: r = Found("(?=(\w))(?:(\w)\w\w|\w)", "ab"): P r
    r = Empty: r = Found("^(?=.*(\d))(?=.*([a-z]))(?:(\w)x|\w)+$", "a1b"): P r
    r = Empty: r = Found("(?=(a))(?:(a)b|(a)c|a)", "a"): P r
    r = Empty: r = Found("(?=(a)(b))(?:(a)c|a)b", "ab"): P r
    r = Empty: r = Found("(x)(?=(a))(?:(a)b|a)", "xa"): P r
    r = Empty: r = Found("(?=(a))(?!(a)b)a", "a"): P r
    r = Empty: r = Found("(?=(a))(?!(a)c|(a)b)ab?", "ab"): P r
    r = Empty: r = Found("(?:(x)|(?=(a))(?:(a)b|a))+", "xa"): P r
    r = Empty: r = Found("(?=(a))(b)?a", "a"): P r
    r = Empty: r = Found("(?=(a))(b)*a", "a"): P r
    r = Empty: r = Found("(?=(a))(b|a)", "a"): P r
    r = Empty: r = Found("(?=(a))((b)|a)", "a"): P r
    r = Empty: r = Found("(?=(a))((b)c|a)", "a"): P r
    r = Empty: r = Found("(?=(a))((a)c|a)", "a"): P r
    r = Empty: r = Found("(?=(ab))a", "ab"): P r
    r = Empty: r = Found("(?=(b))", "ab"): P r
    r = Empty: r = Found("(?=(a))", "a"): P r
    r = Empty: r = Found("(?=(\w\w))", "abcd"): P r
    r = Empty: r = Found("(?=(\w\w))\w", "abcd"): P r
    r = Empty: r = Found("a(?=(b))", "ab"): P r
    r = Empty: r = Found("a(?=(b)(c))b", "abc"): P r
    r = Empty: r = Found("a(?=(bc))b", "abc"): P r
    r = Empty: r = Found("(a(?=(b)))", "ab"): P r
    r = Empty: r = Found("a(?=(b))b", "ab"): P r
    r = Empty: r = Found("a(?=())", "ab"): P r
    r = Empty: r = Found("a(?=b())", "ab"): P r
    r = Empty: r = Found("(?=(a)b)a", "ab"): P r
    r = Empty: r = Found("a(?=b(c))\1", "abc"): P r
    r = Empty: r = Found("(?=(a*)b)\1", "aab"): P r
    Ask_Look1 = Done()
End Function

Public Function Ask_Look2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("(?=\w+(\d))\w", "ab1"): P r
    r = Empty: r = Found("(?=((\w)\w))\w", "abc"): P r
    Ask_Look2 = Done()
End Function

Public Function By_Look() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Changed("(?=(b))", "abc", "[$1]"): P r
    r = Empty: r = Changed("a(?=(b))", "abc", "[$1]"): P r
    r = Empty: r = Changed("(?=(\w\w))\w", "abcd", "[$1]"): P r
    r = Empty: r = Changed("(?=(a))a", "abc", "[$1]"): P r
    r = Empty: r = Changed("\w(?=(\w))", "abc", "$1$&"): P r
    r = Empty: r = Changed("a(?=(b)(c))", "abc", "[$+]"): P r
    By_Look = Done()
End Function

Public Function Ask_Runs() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("(a*)*c", "aaaaaaaaaaaaaaaaaab"): P r
    r = Empty: r = Found("(a|a)*c", "aaaaaaaaaaaaaab"): P r
    r = Empty: r = Found("(?:a?){16}a{16}", "aaaaaaaaaaaaaaaa"): P r
    r = Empty: r = Found("(.*)(.*)(.*)(.*)x", "aaaaaaaaaaaaaaaaaaaaaaaaaaaaaa"): P r
    r = Empty: r = Found("(x+x+)+y", "xxxxxxxxxxxxxxxxxx"): P r
    r = Empty: r = Found("aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa", "aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa"): P r
    r = Empty: r = Found("[ab]{3}c", "ababac"): P r
    r = Empty: r = Found("(?:ab|cd)*(?:cd|x)", "abcdcd"): P r
    r = Empty: r = Found("(?:a*b*)*c", "aabbaac"): P r
    Ask_Runs = Done()
End Function

Public Function Groups_Case() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("(A)\1", "Aa", "gi"): P r
    r = Empty: r = Found("(\w)\1", "aAbB", "gi"): P r
    r = Empty: r = Found("(ä)\1", "äÄ", "gi"): P r
    r = Empty: r = Found("(k)\1", "k" & ChrW(8490), "gi"): P r
    Groups_Case = Done()
End Function

Public Function Ask_Loops1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("(a|b*)*", "aabba"): P r
    r = Empty: r = Found("(a?)*?b", "aab"): P r
    r = Empty: r = Found("(a?){3}", "aa"): P r
    r = Empty: r = Found("(a?){3}b", "aab"): P r
    r = Empty: r = Found("(|a)+", "aa"): P r
    r = Empty: r = Found("(|a)*", "aa"): P r
    r = Empty: r = Found("(|a)+b", "aab"): P r
    r = Empty: r = Found("(a|)+", "aa"): P r
    r = Empty: r = Found("(a*)+?", "aa"): P r
    r = Empty: r = Found("(a*)*?b", "aab"): P r
    r = Empty: r = Found("(a|())*b", "aab"): P r
    r = Empty: r = Found("(?:a?)*?b", "aab"): P r
    r = Empty: r = Found("(a?b??)*", "ab"): P r
    r = Empty: r = Found("(a?b??)*c", "abc"): P r
    r = Empty: r = Found("((a)|(b)|c)*", "abc"): P r
    r = Empty: r = Found("((a)|(b)|c)*", "abca"): P r
    r = Empty: r = Found("(\b)*", "a"): P r
    r = Empty: r = Found("(\b)*a", "a"): P r
    r = Empty: r = Found("(\b)+a", "a"): P r
    r = Empty: r = Found("(a*)*b", "aa"): P r
    r = Empty: r = Found("(?:)*", "a"): P r
    r = Empty: r = Found("(?:){2}a", "a"): P r
    r = Empty: r = Found("()*", "a"): P r
    r = Empty: r = Found("()+", "a"): P r
    r = Empty: r = Found("()?", "a"): P r
    r = Empty: r = Found("()??", "a"): P r
    r = Empty: r = Found("()*?", "a"): P r
    r = Empty: r = Found("(()|a)+b", "aab"): P r
    r = Empty: r = Found("(a{0,2})*", "aaaaa"): P r
    r = Empty: r = Found("(a{0,2})*b", "aaaaab"): P r
    r = Empty: r = Found("(a{0,2}){2}", "aaaaa"): P r
    r = Empty: r = Found("(a{0,2}){2,3}", "aaaaaa"): P r
    r = Empty: r = Found("(a{0,2}){2,}", "aaaaaaa"): P r
    r = Empty: r = Found("(a*?)*", "aa"): P r
    r = Empty: r = Found("(a*?)*b", "aab"): P r
    r = Empty: r = Found("(a*?)+b", "aab"): P r
    r = Empty: r = Found("(a*?){2}b", "aab"): P r
    r = Empty: r = Found("(a??)*b", "aab"): P r
    r = Empty: r = Found("(a|b)*?c", "abc"): P r
    r = Empty: r = Found("(a|b)+?", "ab"): P r
    Ask_Loops1 = Done()
End Function

Public Function Ask_Loops2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("(ab?)+", "aabab"): P r
    r = Empty: r = Found("(ab|a)(bc)?", "abc"): P r
    r = Empty: r = Found("(a+|b+)*c", "aabbc"): P r
    r = Empty: r = Found("(?:(a)|(b))+", "ab"): P r
    r = Empty: r = Found("(?:(a)|(b)|(c))*", "abcab"): P r
    r = Empty: r = Found("((a)|b){2}", "ab"): P r
    r = Empty: r = Found("(?:(a)|b){2,3}", "abab"): P r
    r = Empty: r = Found("(x(a)?)+", "xax"): P r
    r = Empty: r = Found("(x(a)?(b)?)+", "xabxax"): P r
    r = Empty: r = Found("(a(?=(b)?))+", "aab"): P r
    r = Empty: r = Found("(?:a(?!(b)))+", "aab"): P r
    r = Empty: r = Found("(.)*?c", "abc"): P r
    r = Empty: r = Found("(.*)(.*)", "abc"): P r
    r = Empty: r = Found("(.*?)(.*)", "abc"): P r
    r = Empty: r = Found("(.+)(.+)", "abc"): P r
    r = Empty: r = Found("(.??)(.?)(.*)", "abc"): P r
    r = Empty: r = Found("(a*)(ab)*(b*)", "aabb"): P r
    r = Empty: r = Found("(a*)(b|ab)*", "aabb"): P r
    r = Empty: r = Found("((a*)*)*", "aa"): P r
    r = Empty: r = Found("((a*)+)+b", "aab"): P r
    r = Empty: r = Found("((a+)*)*b", "aab"): P r
    Ask_Loops2 = Done()
End Function

Public Function Ask_Places1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("^a", "aa", "g"): P r
    r = Empty: r = Found("^", "aa", "g"): P r
    r = Empty: r = Found("a^b", "ab", "gm"): P r
    r = Empty: r = Found("a$b", "ab", "gm"): P r
    r = Empty: r = Found("$a", "a", "g"): P r
    r = Empty: r = Found("a^", "a", "g"): P r
    r = Empty: r = Found("$^", "", "g"): P r
    r = Empty: r = Found("^$", "", "g"): P r
    r = Empty: r = Found("^$", "a" & ChrW(10) & ChrW(10) & "b", "gm"): P r
    r = Empty: r = Found("^$", "a" & ChrW(13) & ChrW(10) & ChrW(13) & ChrW(10) & "b", "gm"): P r
    r = Empty: r = Found(ChrW(10) & "^b", "a" & ChrW(10) & "b", "gm"): P r
    r = Empty: r = Found("a$" & ChrW(10) & "b", "a" & ChrW(10) & "b", "gm"): P r
    r = Empty: r = Found("a$" & ChrW(13) & ChrW(10) & "b", "a" & ChrW(13) & ChrW(10) & "b", "gm"): P r
    r = Empty: r = Found("(^a|b)", "abab", "g"): P r
    r = Empty: r = Found("(?:^|,)([^,]*)", "a,,b", "g"): P r
    r = Empty: r = Found("(^|,)([^,]*)", ",a", "g"): P r
    r = Empty: r = Found("^\s*$", " " & ChrW(10) & " " & ChrW(10), "gm"): P r
    r = Empty: r = Found("^.*$", "ab" & ChrW(10) & "cd" & ChrW(13) & ChrW(10) & "ef", "gm"): P r
    r = Empty: r = Found("^.*$", "ab" & ChrW(10) & "cd", "g"): P r
    r = Empty: r = Found(".*", "ab" & ChrW(10) & "cd", "g"): P r
    r = Empty: r = Found(".*$", "ab" & ChrW(10) & "cd", "g"): P r
    r = Empty: r = Found(ChrW(8232) & "^b", "a" & ChrW(8232) & "b", "gm"): P r
    r = Empty: r = Found("^b", "a" & ChrW(8232) & "b", "gm"): P r
    r = Empty: r = Found("^b", "a" & ChrW(133) & "b", "gm"): P r
    r = Empty: r = Found("^b", "a" & ChrW(12) & "b", "gm"): P r
    r = Empty: r = Found("^b", "a" & ChrW(11) & "b", "gm"): P r
    r = Empty: r = Found("a$", "a" & ChrW(8232) & "b", "gm"): P r
    r = Empty: r = Found("a$", "a" & ChrW(13) & "b", "gm"): P r
    r = Empty: r = Found("a$", "a" & ChrW(13) & ChrW(10) & "b", "gm"): P r
    r = Empty: r = Found("\b", "ä1ä", "g"): P r
    r = Empty: r = Found("\bä", "äa", "g"): P r
    r = Empty: r = Found("\b.", "a ä_-1", "g"): P r
    r = Empty: r = Found("\B", "ab c", "g"): P r
    r = Empty: r = Found("\B", "", "g"): P r
    r = Empty: r = Found("\b", "", "g"): P r
    r = Empty: r = Found("\b", " ", "g"): P r
    r = Empty: r = Found("\B", " ", "g"): P r
    r = Empty: r = Found("\bfoo\b", "foo-foo_foo", "g"): P r
    r = Empty: r = Found("\Bo\B", "foooo", "g"): P r
    r = Empty: r = Found("a", "aa", ""): P r
    Ask_Places1 = Done()
End Function

Public Function Ask_Places2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Found("a*", "baa", ""): P r
    r = Empty: r = Found("", "ab", ""): P r
    r = Empty: r = Found("a", "", "g"): P r
    r = Empty: r = Found("(?:)", "", "g"): P r
    r = Empty: r = Found("a|b|c", "cab", "g"): P r
    r = Empty: r = Found("ab|a|b", "abba", "g"): P r
    r = Empty: r = Found("abc|ab|a", "abab", "g"): P r
    r = Empty: r = Found("(?:a|b)c|d", "bcad", "g"): P r
    r = Empty: r = Found("a|b*", "bba", "g"): P r
    r = Empty: r = Found("()|a", "a", "g"): P r
    r = Empty: r = Found("(a|)(b|)", "ab", "g"): P r
    r = Empty: r = Found("a.?b", "a" & ChrW(10) & "b ab a" & ChrW(13) & "b", "g"): P r
    r = Empty: r = Found("[^b]", "a" & ChrW(10) & "b", "g"): P r
    r = Empty: r = Found("a[^]b]", "a]a" & ChrW(10), "g"): P r
    Ask_Places2 = Done()
End Function

Public Function Ask_By1() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Changed("a", "xay", "$+"): P r
    r = Empty: r = Changed("(a)", "xay", "$+"): P r
    r = Empty: r = Changed("(a)(b)?", "xay", "$+"): P r
    r = Empty: r = Changed("(a)|(b)", "ab", "<$+>"): P r
    r = Empty: r = Changed("(a)(b)", "xaby", "$+"): P r
    r = Empty: r = Changed("(b)?a", "a", "<$+>"): P r
    r = Empty: r = Changed("a", "xay", "$_"): P r
    r = Empty: r = Changed("a", "xay", "$&$&"): P r
    r = Empty: r = Changed("a", "xay", "$$&"): P r
    r = Empty: r = Changed("a", "xay", "$$$"): P r
    r = Empty: r = Changed("a", "xay", "$ 1"): P r
    r = Empty: r = Changed("(a)", "xay", "$1a"): P r
    r = Empty: r = Changed("(a)", "xay", "$11"): P r
    r = Empty: r = Changed("(a)", "xay", "$1$"): P r
    r = Empty: r = Changed("(a)", "xay", "$$1"): P r
    r = Empty: r = Changed("(a)", "xay", "$$$1"): P r
    r = Empty: r = Changed("(a)", "xay", "${1}"): P r
    r = Empty: r = Changed("(a)", "xay", "$<1>"): P r
    r = Empty: r = Changed("(a)", "xay", "$2"): P r
    r = Empty: r = Changed("(a)", "xay", "$20"): P r
    r = Empty: r = Changed("(a)", "xay", "$02"): P r
    r = Empty: r = Changed("(a)", "xay", "$00"): P r
    r = Empty: r = Changed("(a)", "xay", "$0"): P r
    r = Empty: r = Changed("(a)(b)(c)(d)(e)(f)(g)(h)(i)(j)", "abcdefghij", "$10"): P r
    r = Empty: r = Changed("(a)(b)(c)(d)(e)(f)(g)(h)(i)(j)", "abcdefghij", "$11"): P r
    r = Empty: r = Changed("(a)(b)(c)(d)(e)(f)(g)(h)(i)(j)", "abcdefghij", "$101"): P r
    r = Empty: r = Changed("(a)(b)(c)(d)(e)(f)(g)(h)(i)(j)", "abcdefghij", "$09"): P r
    r = Empty: r = Changed("(a)", "xay", "$1$1"): P r
    r = Empty: r = Changed("a", "xayaz", "[$`|$']"): P r
    r = Empty: r = Changed("", "ab", "[$`|$'|$&]"): P r
    r = Empty: r = Changed("(a)", "xay", "\$1"): P r
    r = Empty: r = Changed("(a)", "xay", "\1"): P r
    r = Empty: r = Changed("a", "xay", "$ä"): P r
    r = Empty: r = Changed("(a)", "xay", "$A"): P r
    r = Empty: r = Changed("a", "aaa", "aa"): P r
    r = Empty: r = Changed("a*", "baac", "-"): P r
    r = Empty: r = Changed("(a*)", "baac", "<$1>"): P r
    r = Empty: r = Changed("^", "a" & ChrW(10) & "b", ">"): P r
    r = Empty: r = Changed("$", "a" & ChrW(10) & "b", "<"): P r
    r = Empty: r = Changed("x", "abc", "$&"): P r
    Ask_By1 = Done()
End Function

Public Function Ask_By2() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Changed("(z)?b", "abc", "[$1]"): P r
    r = Empty: r = Changed("a", "xay", "$" & ChrW(10)): P r
    r = Empty: r = Changed("a", "xay", "$'$`"): P r
    r = Empty: r = Changed("(a)(b)", "ab", "$2$1$3"): P r
    Ask_By2 = Done()
End Function

Public Function By_Flags() As String
    Dim r As Variant
    On Error Resume Next
    r = Empty: r = Changed("^", "a" & ChrW(10) & "b" & ChrW(13) & ChrW(10) & "c", ">", "gm"): P r
    r = Empty: r = Changed("$", "a" & ChrW(10) & "b" & ChrW(13) & ChrW(10) & "c", "<", "gm"): P r
    r = Empty: r = Changed("A", "aXa", "-", "i"): P r
    r = Empty: r = Changed("a", "aXa", "-", ""): P r
    r = Empty: r = Changed("", "abc", "-", ""): P r
    r = Empty: r = Changed("$", "abc", "-", ""): P r
    r = Empty: r = Changed("b*", "abc", "-", ""): P r
    By_Flags = Done()
End Function
Public Function Objects() As String
    Dim r As Object, m As Object, c As Object, v As Variant, s As String, x As Variant
    On Error Resume Next
    Set r = CreateObject("VBScript.RegExp"): r.pattern = "(a)(b)?": r.Global = True: Set c = r.Execute("abaxa")
    x = Empty: x = c.Count: P x
    x = Empty: x = c.Item(1).Value: P x
    x = Empty: x = c.Item(3).Value: P x
    x = Empty: x = c.Item: P x
    x = Empty: x = c.Item("1").FirstIndex: P x
    x = Empty: x = c.Item(1.6).FirstIndex: P x
    x = Empty: x = c.Item("x"): P x
    x = Empty: x = c(0) & c(1): P x
    x = Empty: x = VarType(c(0)): P x
    Set m = c(0)
    x = Empty: x = m.SubMatches(1): P x
    x = Empty: x = m.SubMatches(2): P x
    x = Empty: x = m.SubMatches(-1): P x
    x = Empty: x = m.SubMatches.Item(0): P x
    x = Empty: x = c(1).SubMatches(1): P x
    x = Empty: x = m.SubMatches.Count: P x
    m.Value = "x": P 0
    m.FirstIndex = 3: P 0
    c.Count = 3: P 0
    For Each v In c: s = s & TypeName(v) & " " & v & ",": Next: P s: s = ""
    For Each v In m.SubMatches: s = s & TypeName(v) & ",": Next: P s: s = ""
    r.pattern = "x": P m.Value
    P c.Count: P r.Execute("abc").Count
    Set r = CreateObject("VBScript.RegExp")
    x = Empty: x = r.Test(): P x
    x = Empty: x = r.Test(5): P x
    x = Empty: x = r.Test(Array(1)): P x
    x = Empty: x = r.Test(Null): P x
    x = Empty: x = r.Test(Nothing): P x
    x = Empty: x = r.Test(CVErr(3)): P x
    x = Empty: x = r.Test(r): P x
    x = Empty: x = r.Replace("a"): P x
    x = Empty: x = r.Replace("", Null): P x
    x = Empty: x = r.Replace("", 5): P x
    x = Empty: x = r.Replace("", Empty): P x
    x = Empty: x = r.Replace("", Array(1)): P x
    x = Empty: x = r.Replace("", r): P x
    x = Empty: x = r.Replace("", 1.5): P x
    x = Empty: x = r.Replace("", True): P x
    x = Empty: x = r.Replace("", #1/2/2000#): P x
    r.Global = 1: P r.Global
    r.Global = "True": P r.Global
    r.Global = "x": P 0
    r.IgnoreCase = Null: P 0
    r.pattern = Empty: P r.pattern
    r.pattern = Nothing: P 0
    r.pattern = Array(1): P 0
    r.pattern = CVErr(2): P 0
    r.pattern = 1.5: P r.pattern
    r.pattern = "(": P 0
    x = Empty: x = r.Test("a"): P x
    x = Err.Description: P Err.Source
    r.pattern = "a": x = Empty: x = r.Test("a"): P x
    x = Empty: x = r.Execute("a")(1): P x
    Objects = Done()
End Function
Public Function Sources() As String
    Dim r As Object, v As Variant, x As Variant
    On Error Resume Next
    Set r = CreateObject("VBScript.RegExp")
    For Each v In Array("(", ")", "[", "*", "[b-a]", "\", "a{2,1}", "(?<a)")
        r.pattern = v: Err.Clear: x = r.Test("a"): Sources = Sources & v & " " & Err.Number & " " & Err.Source & " " & Err.HelpContext & " " & Right(Err.HelpFile, 9) & "|"
    Next
    Err.Clear: P Sources
    Sources = Done()
End Function
