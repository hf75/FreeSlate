' What the operators give for values of every type in variants: the type of the result and its value, or the error.
' Short names of types: Y Byte, I Integer, L Long, LL LongLong, S Single, D Double, C Currency, N Decimal, T Date, B Boolean, $ String.
Private Type Eight
    v As Double
End Type
Private Type TwoLongs
    lo As Long
    hi As Long
End Type
Private samples(1 To 40) As Variant, many As Long, out As String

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

Private Sub Take(v As Variant)
    many = many + 1
    If IsObject(v) Then Set samples(many) = v Else samples(many) = v
End Sub

Private Sub Fill(ByVal which As Long)
    many = 0
    Take Empty
    Take Null
    Take True
    Take CByte(200)
    Take -7
    If which = 1 Then
        Take 32767
        Take 2147483647
        Take 9223372036854775807^
    Else
        Take 3
        Take 70000
        Take 5000000000^
    End If
    Take 1.5!
    Take -2.25
    If which = 1 Then
        Take 1E+300
        Take 922337203685477.5807@
        Take CDec("79228162514264337593543950335")
    Else
        Take 0.1
        Take 1.2345@
        Take CDec("0.1")
    End If
    Take #1/2/2000 12:00:00 PM#
    Take "12"
    Take "abc"
    Take ""
    Take CVErr(2007)
    Take Nothing
    Take Array(1, 2)
End Sub

Private Function Work(ByVal op As String, a As Variant, b As Variant) As Variant
    Select Case op
        Case "+": Work = a + b
        Case "-": Work = a - b
        Case "*": Work = a * b
        Case "/": Work = a / b
        Case "\": Work = a \ b
        Case "Mod": Work = a Mod b
        Case "^": Work = a ^ b
        Case "&": Work = a & b
        Case "=": Work = a = b
        Case "<": Work = a < b
        Case ">=": Work = a >= b
        Case "And": Work = a And b
        Case "Or": Work = a Or b
        Case "Xor": Work = a Xor b
        Case "Eqv": Work = a Eqv b
        Case "Imp": Work = a Imp b
        Case "Like": Work = a Like b
        Case "neg": Work = -a
        Case "Not": Work = Not a
        Case "plus": Work = +a
    End Select
End Function

Private Function Table(ByVal op As String, ByVal which As Long) As String
    Dim i As Long, j As Long, s As String, r As Variant, all As String
    Fill which
    For i = 1 To many
        s = Show(samples(i)) & " " & op & ":"
        For j = 1 To many
            On Error Resume Next
            Err.Clear
            r = Empty
            r = Work(op, samples(i), samples(j))
            If Err.Number <> 0 Then
                s = s & " | E" & Err.Number
            Else
                On Error GoTo 0
                s = s & " | " & Show(r)
            End If
            If op = "neg" Or op = "Not" Or op = "plus" Then Exit For
        Next
        all = all & s & vbLf
    Next
    Table = all
End Function

Public Function Ops_Add1() As String: Ops_Add1 = Table("+", 1): End Function
Public Function Ops_Add2() As String: Ops_Add2 = Table("+", 2): End Function
Public Function Ops_Sub1() As String: Ops_Sub1 = Table("-", 1): End Function
Public Function Ops_Sub2() As String: Ops_Sub2 = Table("-", 2): End Function
Public Function Ops_Mul1() As String: Ops_Mul1 = Table("*", 1): End Function
Public Function Ops_Mul2() As String: Ops_Mul2 = Table("*", 2): End Function
Public Function Ops_Div1() As String: Ops_Div1 = Table("/", 1): End Function
Public Function Ops_Div2() As String: Ops_Div2 = Table("/", 2): End Function
Public Function Ops_Int1() As String: Ops_Int1 = Table("\", 1): End Function
Public Function Ops_Int2() As String: Ops_Int2 = Table("\", 2): End Function
Public Function Ops_Mod1() As String: Ops_Mod1 = Table("Mod", 1): End Function
Public Function Ops_Mod2() As String: Ops_Mod2 = Table("Mod", 2): End Function
Public Function Ops_Pow1() As String: Ops_Pow1 = Table("^", 1): End Function
Public Function Ops_Pow2() As String: Ops_Pow2 = Table("^", 2): End Function
Public Function Ops_Cat1() As String: Ops_Cat1 = Table("&", 1): End Function
Public Function Ops_Cat2() As String: Ops_Cat2 = Table("&", 2): End Function
Public Function Ops_Eq1() As String: Ops_Eq1 = Table("=", 1): End Function
Public Function Ops_Eq2() As String: Ops_Eq2 = Table("=", 2): End Function
Public Function Ops_Lt1() As String: Ops_Lt1 = Table("<", 1): End Function
Public Function Ops_Lt2() As String: Ops_Lt2 = Table("<", 2): End Function
Public Function Ops_Ge2() As String: Ops_Ge2 = Table(">=", 2): End Function
Public Function Ops_And1() As String: Ops_And1 = Table("And", 1): End Function
Public Function Ops_And2() As String: Ops_And2 = Table("And", 2): End Function
Public Function Ops_Or2() As String: Ops_Or2 = Table("Or", 2): End Function
Public Function Ops_Xor2() As String: Ops_Xor2 = Table("Xor", 2): End Function
Public Function Ops_Eqv2() As String: Ops_Eqv2 = Table("Eqv", 2): End Function
Public Function Ops_Imp2() As String: Ops_Imp2 = Table("Imp", 2): End Function
Public Function Ops_Like2() As String: Ops_Like2 = Table("Like", 2): End Function
Public Function Ops_Neg1() As String: Ops_Neg1 = Table("neg", 1): End Function
Public Function Ops_Neg2() As String: Ops_Neg2 = Table("neg", 2): End Function
Public Function Ops_Not1() As String: Ops_Not1 = Table("Not", 1): End Function
Public Function Ops_Not2() As String: Ops_Not2 = Table("Not", 2): End Function
Public Function Ops_Plus2() As String: Ops_Plus2 = Table("plus", 2): End Function
