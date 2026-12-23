' Helpers of 01-operators.
Private Type Eight
    v As Double
End Type
Private Type TwoLongs
    lo As Long
    hi As Long
End Type

Public Function Bits(ByVal d As Double) As String
    Dim e As Eight, t As TwoLongs
    e.v = d
    LSet t = e
    Bits = Right$("0000000" & Hex$(t.hi), 8) & Right$("0000000" & Hex$(t.lo), 8)
End Function

Public Function Show(v As Variant) As String
    Dim i As Long, s As String
    If IsObject(v) Then
        If v Is Nothing Then Show = "Nothing" Else Show = TypeName(v)
        Exit Function
    End If
    If IsArray(v) Then
        s = TypeName(v) & "["
        For i = LBound(v) To UBound(v)
            If i > LBound(v) Then s = s & ";"
            s = s & Show(v(i))
        Next
        Show = s & "]"
        Exit Function
    End If
    Select Case VarType(v)
        Case vbEmpty: Show = "Empty"
        Case vbNull: Show = "Null"
        Case vbError: Show = "err" & Str$(CLng(v))
        Case vbString: Show = "$" & v
        Case vbBoolean: Show = "B" & CInt(v)
        Case vbByte: Show = "Y" & CStr(v)
        Case vbInteger: Show = "I" & CStr(v)
        Case vbLong: Show = "L" & CStr(v)
        Case vbLongLong: Show = "LL" & CStr(v)
        Case vbCurrency: Show = "C" & CStr(v)
        Case vbDecimal: Show = "N" & CStr(v)
        Case vbSingle: Show = "S" & CStr(v): If CSng(CStr(v)) <> v Then Show = Show & "=" & Bits(CDbl(v))
        Case vbDouble: Show = "D" & CStr(v): If Bits(CDbl(CStr(v))) <> Bits(CDbl(v)) Then Show = Show & "=" & Bits(CDbl(v))
        Case vbDate: Show = "T" & CStr(CDbl(v)): If Bits(CDbl(CStr(CDbl(v)))) <> Bits(CDbl(v)) Then Show = Show & "=" & Bits(CDbl(v))
        Case Else: Show = "?" & VarType(v)
    End Select
End Function

'== Conversions
' What the functions of conversion make of values: numbers at the edges of the types, texts in many notations.
Private s As String

Private Sub A(ByVal text As String)
    s = s & text
End Sub

Private Function Conv(ByVal which As Long, v As Variant) As Variant
    Select Case which
        Case 1: Conv = CBool(v)
        Case 2: Conv = CByte(v)
        Case 3: Conv = CInt(v)
        Case 4: Conv = CLng(v)
        Case 5: Conv = CLngLng(v)
        Case 6: Conv = CSng(v)
        Case 7: Conv = CDbl(v)
        Case 8: Conv = CCur(v)
        Case 9: Conv = CDec(v)
        Case 10: Conv = CDate(v)
        Case 11: Conv = CStr(v)
        Case 12: Conv = CVar(v)
        Case 13: Conv = CVErr(v)
        Case 14: Conv = Int(v)
        Case 15: Conv = Fix(v)
        Case 16: Conv = Abs(v)
        Case 17: Conv = Sgn(v)
        Case 18: Conv = Hex$(v)
        Case 19: Conv = Oct$(v)
        Case 20: Conv = Str$(v)
        Case 21: Conv = Round(v)
        Case 22: Conv = IsNumeric(v)
        Case 23: Conv = IsDate(v)
        Case 24: Conv = Val(v)
        Case 25: Conv = Len(v)
        Case 26: Conv = Year(v)
        Case 27: Conv = Sqr(v)
    End Select
End Function

Private Function Row(v As Variant, ByVal first As Long, ByVal last As Long) As String
    Dim i As Long, r As Variant, t As String
    On Error Resume Next
    t = Show(v) & ":"
    For i = first To last
        Err.Clear
        r = Conv(i, v)
        If Err.Number <> 0 Then t = t & " | E" & Err.Number Else t = t & " | " & Show(r)
    Next
    Row = t & vbLf
End Function

Private Function All(ByVal first As Long, ByVal last As Long, ParamArray v() As Variant) As String
    Dim i As Long, t As String
    For i = 0 To UBound(v)
        t = t & Row(v(i), first, last)
    Next
    All = t
End Function

Public Function Numbers1() As String
    Numbers1 = All(1, 21, Empty, Null, True, False, CByte(0), CByte(255), _
        -1, 0, 32767, -32768, 32768&, 65535&, _
        2147483647, -2147483648#, 4294967295#, 9007199254740993^, 9223372036854775807^, 0.5, _
        1.5, 2.5)
End Function

Public Function Numbers2() As String
    Numbers2 = All(1, 21, -0.5, -1.5, -2.5, 0.4999999999999999, 255.4, 255.5, _
        -0.5!, 2.5!, 0.1!, 16777217!, 3.402823E+38!, 1E-45!, _
        1E+300, -1E+300, 1E-300, 0.1, 1/3#, 2/3#, _
        123456789012345678#, 1E+15)
End Function

Public Function Numbers3() As String
    Numbers3 = All(1, 21, 999999999999999#, 1E+16, 0.0001, 0.00001, 0.000123456789012345678, 1234567.891, _
        1.2345@, -1.2345@, 0.00005@, 922337203685477.5807@, 922337203685477.5#, 922337203685478#, _
        0.12345, 0.12335, 0.12345678, 1.00005, 1.00015, CDec("0.12345678901234567890"), _
        CDec("79228162514264337593543950335"), CDec("-1.50"))
End Function

Public Function Numbers4() As String
    Numbers4 = All(1, 21, CDec("2.50"), CDec("0.00"), #1/2/2000#, #1/2/2000 3:04:05 PM#, #12:30:00 PM#, #12/31/1899#, _
        #12/29/1899 6:00:00 AM#, 2958465.9999, 2958466, -657434, -657435, CVErr(2007), _
        CVErr(0), CVErr(65535), Nothing, Array(1))
End Function

Public Function NumbersIs1() As String
    NumbersIs1 = All(22, 27, Empty, Null, True, False, CByte(0), CByte(255), _
        -1, 0, 32767, -32768, 32768&, 65535&, _
        2147483647, -2147483648#, 4294967295#, 9007199254740993^, 9223372036854775807^, 0.5, _
        1.5, 2.5, -0.5, -1.5, -2.5, 0.4999999999999999, _
        255.4, 255.5, -0.5!, 2.5!, 0.1!, 16777217!, _
        3.402823E+38!, 1E-45!, 1E+300, -1E+300, 1E-300, 0.1, _
        1/3#, 2/3#, 123456789012345678#, 1E+15)
End Function

Public Function NumbersIs2() As String
    NumbersIs2 = All(22, 27, 999999999999999#, 1E+16, 0.0001, 0.00001, 0.000123456789012345678, 1234567.891, _
        1.2345@, -1.2345@, 0.00005@, 922337203685477.5807@, 922337203685477.5#, 922337203685478#, _
        0.12345, 0.12335, 0.12345678, 1.00005, 1.00015, CDec("0.12345678901234567890"), _
        CDec("79228162514264337593543950335"), CDec("-1.50"), CDec("2.50"), CDec("0.00"), #1/2/2000#, #1/2/2000 3:04:05 PM#, _
        #12:30:00 PM#, #12/31/1899#, #12/29/1899 6:00:00 AM#, 2958465.9999, 2958466, -657434, _
        -657435, CVErr(2007), CVErr(0), CVErr(65535), Nothing, Array(1))
End Function

Public Function Texts1() As String
    Texts1 = All(1, 12, "", "0", "12", "12,5", "12.5", "1.234", _
        "1.234,5", "1,234.5", "1.2.3", "1..2", "1.23", "12.34.56", _
        " 12 ", "12 ", ChrW(9) & "12", "1 2", "+5", "-5", _
        "5-", "- 5")
End Function

Public Function Texts2() As String
    Texts2 = All(1, 12, "(5)", "(-5)", "5%", "5 %", "5 " & ChrW(8364), ChrW(8364) & "5", _
        ChrW(8364) & " 5", "$5", "5$", "1E3", "1e+3", "1E-3", _
        "1E", "E3", "1D3", "1d-3", "&H10", "&HFFFF", _
        "&HFFFF&", "&hffffffff")
End Function

Public Function Texts3() As String
    Texts3 = All(1, 12, "&O17", "&17", "&H", "&HG", "0x10", "1&", _
        "1%", "1#", "1!", "1@", "1^", "True", _
        "False", "true", "Wahr", "Falsch", "WAHR", "falsch", _
        "Yes", "inf")
End Function

Public Function Texts4() As String
    Texts4 = All(1, 12, "INF", "nan", "NaN", "1.797693134862315E308", "1,8E308", "1E400", _
        "-1E400", "1E-400", "3,4028235E38", "3,5E38", "255", "256", _
        "255,5", "32767,4", "32767,5", "-32768,5", "2147483647,5", "922337203685477,5807", _
        "922337203685477,5808", "79228162514264337593543950335")
End Function

Public Function Texts5() As String
    Texts5 = All(1, 12, "79228162514264337593543950336", "0,1", "0,12345678901234567890123456789012", ".5", ",5", "5,", _
        "5.", "-,5", "1.1.2000", "1.2.2000", "1/2/2000", "2000-01-02", _
        "31.12.1999 23:59:59", "12:30", "12:30:15", "25:00", "1. Januar 2000", "1 Jan 2000", _
        "1. Mai", "Januar")
End Function

Public Function Texts6() As String
    Texts6 = All(1, 12, "Montag", "30.2.2000", "12:30 PM", "12 PM", "3:00 am", "1.2.", _
        "1.2", "1/2", "13/14", "2/30", "#1/2/2000#", "12abc", _
        "abc", "null", "Nothing", "1 000", "1_000", ChrW(1635), _
        ChrW(65297) & ChrW(65298), "1 000")
End Function

Public Function Texts7() As String
    Texts7 = All(1, 12, "--5", "+-5", "1e5e", "1,5e1,5", "- 5", "1.000.000", _
        "1.00.000", ".1.", "00012", "0,0", "-0", "1e", _
        "1 e3", "1E 3", "1E+", "1E+0003", "1E0000000000003")
End Function

Public Function TextsIs1() As String
    TextsIs1 = All(14, 24, "", "0", "12", "12,5", "12.5", "1.234", _
        "1.234,5", "1,234.5", "1.2.3", "1..2", "1.23", "12.34.56", _
        " 12 ", "12 ", ChrW(9) & "12", "1 2", "+5", "-5", _
        "5-", "- 5")
End Function

Public Function TextsIs2() As String
    TextsIs2 = All(14, 24, "(5)", "(-5)", "5%", "5 %", "5 " & ChrW(8364), ChrW(8364) & "5", _
        ChrW(8364) & " 5", "$5", "5$", "1E3", "1e+3", "1E-3", _
        "1E", "E3", "1D3", "1d-3", "&H10", "&HFFFF", _
        "&HFFFF&", "&hffffffff")
End Function

Public Function TextsIs3() As String
    TextsIs3 = All(14, 24, "&O17", "&17", "&H", "&HG", "0x10", "1&", _
        "1%", "1#", "1!", "1@", "1^", "True", _
        "False", "true", "Wahr", "Falsch", "WAHR", "falsch", _
        "Yes", "inf")
End Function

Public Function TextsIs4() As String
    TextsIs4 = All(14, 24, "INF", "nan", "NaN", "1.797693134862315E308", "1,8E308", "1E400", _
        "-1E400", "1E-400", "3,4028235E38", "3,5E38", "255", "256", _
        "255,5", "32767,4", "32767,5", "-32768,5", "2147483647,5", "922337203685477,5807", _
        "922337203685477,5808", "79228162514264337593543950335")
End Function

Public Function TextsIs5() As String
    TextsIs5 = All(14, 24, "79228162514264337593543950336", "0,1", "0,12345678901234567890123456789012", ".5", ",5", "5,", _
        "5.", "-,5", "1.1.2000", "1.2.2000", "1/2/2000", "2000-01-02", _
        "31.12.1999 23:59:59", "12:30", "12:30:15", "25:00", "1. Januar 2000", "1 Jan 2000", _
        "1. Mai", "Januar")
End Function

Public Function TextsIs6() As String
    TextsIs6 = All(14, 24, "Montag", "30.2.2000", "12:30 PM", "12 PM", "3:00 am", "1.2.", _
        "1.2", "1/2", "13/14", "2/30", "#1/2/2000#", "12abc", _
        "abc", "null", "Nothing", "1 000", "1_000", ChrW(1635), _
        ChrW(65297) & ChrW(65298), "1 000")
End Function

Public Function TextsIs7() As String
    TextsIs7 = All(14, 24, "--5", "+-5", "1e5e", "1,5e1,5", "- 5", "1.000.000", _
        "1.00.000", ".1.", "00012", "0,0", "-0", "1e", _
        "1 e3", "1E 3", "1E+", "1E+0003", "1E0000000000003")
End Function
