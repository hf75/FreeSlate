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
'== Typed
' What the operators give for operands of declared types: the first letter of a variable is its type (y Byte, i Integer, l Long, q LongLong,
' s Single, d Double, c Currency, t Date, b Boolean, z String, v Variant), the second whether its value is large (1) or small (2).
Private out As String
Private y1 As Byte, y2 As Byte
Private i1 As Integer, i2 As Integer
Private l1 As Long, l2 As Long
Private q1 As LongLong, q2 As LongLong
Private s1 As Single, s2 As Single
Private d1 As Double, d2 As Double
Private c1 As Currency, c2 As Currency
Private t1 As Date, t2 As Date
Private b1 As Boolean, b2 As Boolean
Private z1 As String, z2 As String
Private v1 As Variant, v2 As Variant

Private Sub Fill()
    out = ""
    y1 = 200: y2 = 2
    i1 = 30000: i2 = 3
    l1 = 2000000000: l2 = 4
    q1 = 9000000000000000000^: q2 = 5
    s1 = 3E+38: s2 = 2.5
    d1 = 1E+308: d2 = 0.1
    c1 = 900000000000000@: c2 = 1.2345
    t1 = #12/31/9999#: t2 = #1/2/2000 6:00:00 PM#
    b1 = True: b2 = True
    z1 = "12": z2 = "7"
    v1 = CDec("1.5"): v2 = 6
End Sub

Private Sub P(v As Variant)
    out = out & " | " & Show(v)
End Sub

Private Sub E()
    out = out & " | E" & Err.Number
End Sub

Public Function Typed_Add1() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y1 +": P y1 + y1: P y1 + i1: P y1 + l1: P y1 + q1: P y1 + s1: P y1 + d1: P y1 + c1: P y1 + t1: P y1 + b1: P y1 + z1: P y1 + v1
    out = out & vbLf & "i1 +": P i1 + y1: P i1 + i1: P i1 + l1: P i1 + q1: P i1 + s1: P i1 + d1: P i1 + c1: P i1 + t1: P i1 + b1: P i1 + z1: P i1 + v1
    out = out & vbLf & "l1 +": P l1 + y1: P l1 + i1: P l1 + l1: P l1 + q1: P l1 + s1: P l1 + d1: P l1 + c1: P l1 + t1: P l1 + b1: P l1 + z1: P l1 + v1
    out = out & vbLf & "q1 +": P q1 + y1: P q1 + i1: P q1 + l1: P q1 + q1: P q1 + s1: P q1 + d1: P q1 + c1: P q1 + t1: P q1 + b1: P q1 + z1: P q1 + v1
    out = out & vbLf & "s1 +": P s1 + y1: P s1 + i1: P s1 + l1: P s1 + q1: P s1 + s1: P s1 + d1: P s1 + c1: P s1 + t1: P s1 + b1: P s1 + z1: P s1 + v1
    out = out & vbLf & "d1 +": P d1 + y1: P d1 + i1: P d1 + l1: P d1 + q1: P d1 + s1: P d1 + d1: P d1 + c1: P d1 + t1: P d1 + b1: P d1 + z1: P d1 + v1
    out = out & vbLf & "c1 +": P c1 + y1: P c1 + i1: P c1 + l1: P c1 + q1: P c1 + s1: P c1 + d1: P c1 + c1: P c1 + t1: P c1 + b1: P c1 + z1: P c1 + v1
    out = out & vbLf & "t1 +": P t1 + y1: P t1 + i1: P t1 + l1: P t1 + q1: P t1 + s1: P t1 + d1: P t1 + c1: P t1 + t1: P t1 + b1: P t1 + z1: P t1 + v1
    out = out & vbLf & "b1 +": P b1 + y1: P b1 + i1: P b1 + l1: P b1 + q1: P b1 + s1: P b1 + d1: P b1 + c1: P b1 + t1: P b1 + b1: P b1 + z1: P b1 + v1
    out = out & vbLf & "z1 +": P z1 + y1: P z1 + i1: P z1 + l1: P z1 + q1: P z1 + s1: P z1 + d1: P z1 + c1: P z1 + t1: P z1 + b1: P z1 + z1: P z1 + v1
    out = out & vbLf & "v1 +": P v1 + y1: P v1 + i1: P v1 + l1: P v1 + q1: P v1 + s1: P v1 + d1: P v1 + c1: P v1 + t1: P v1 + b1: P v1 + z1: P v1 + v1
    Typed_Add1 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_Add2() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y2 +": P y2 + y2: P y2 + i2: P y2 + l2: P y2 + q2: P y2 + s2: P y2 + d2: P y2 + c2: P y2 + t2: P y2 + b2: P y2 + z2: P y2 + v2
    out = out & vbLf & "i2 +": P i2 + y2: P i2 + i2: P i2 + l2: P i2 + q2: P i2 + s2: P i2 + d2: P i2 + c2: P i2 + t2: P i2 + b2: P i2 + z2: P i2 + v2
    out = out & vbLf & "l2 +": P l2 + y2: P l2 + i2: P l2 + l2: P l2 + q2: P l2 + s2: P l2 + d2: P l2 + c2: P l2 + t2: P l2 + b2: P l2 + z2: P l2 + v2
    out = out & vbLf & "q2 +": P q2 + y2: P q2 + i2: P q2 + l2: P q2 + q2: P q2 + s2: P q2 + d2: P q2 + c2: P q2 + t2: P q2 + b2: P q2 + z2: P q2 + v2
    out = out & vbLf & "s2 +": P s2 + y2: P s2 + i2: P s2 + l2: P s2 + q2: P s2 + s2: P s2 + d2: P s2 + c2: P s2 + t2: P s2 + b2: P s2 + z2: P s2 + v2
    out = out & vbLf & "d2 +": P d2 + y2: P d2 + i2: P d2 + l2: P d2 + q2: P d2 + s2: P d2 + d2: P d2 + c2: P d2 + t2: P d2 + b2: P d2 + z2: P d2 + v2
    out = out & vbLf & "c2 +": P c2 + y2: P c2 + i2: P c2 + l2: P c2 + q2: P c2 + s2: P c2 + d2: P c2 + c2: P c2 + t2: P c2 + b2: P c2 + z2: P c2 + v2
    out = out & vbLf & "t2 +": P t2 + y2: P t2 + i2: P t2 + l2: P t2 + q2: P t2 + s2: P t2 + d2: P t2 + c2: P t2 + t2: P t2 + b2: P t2 + z2: P t2 + v2
    out = out & vbLf & "b2 +": P b2 + y2: P b2 + i2: P b2 + l2: P b2 + q2: P b2 + s2: P b2 + d2: P b2 + c2: P b2 + t2: P b2 + b2: P b2 + z2: P b2 + v2
    out = out & vbLf & "z2 +": P z2 + y2: P z2 + i2: P z2 + l2: P z2 + q2: P z2 + s2: P z2 + d2: P z2 + c2: P z2 + t2: P z2 + b2: P z2 + z2: P z2 + v2
    out = out & vbLf & "v2 +": P v2 + y2: P v2 + i2: P v2 + l2: P v2 + q2: P v2 + s2: P v2 + d2: P v2 + c2: P v2 + t2: P v2 + b2: P v2 + z2: P v2 + v2
    Typed_Add2 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_Sub1() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y1 -": P y1 - y1: P y1 - i1: P y1 - l1: P y1 - q1: P y1 - s1: P y1 - d1: P y1 - c1: P y1 - t1: P y1 - b1: P y1 - z1: P y1 - v1
    out = out & vbLf & "i1 -": P i1 - y1: P i1 - i1: P i1 - l1: P i1 - q1: P i1 - s1: P i1 - d1: P i1 - c1: P i1 - t1: P i1 - b1: P i1 - z1: P i1 - v1
    out = out & vbLf & "l1 -": P l1 - y1: P l1 - i1: P l1 - l1: P l1 - q1: P l1 - s1: P l1 - d1: P l1 - c1: P l1 - t1: P l1 - b1: P l1 - z1: P l1 - v1
    out = out & vbLf & "q1 -": P q1 - y1: P q1 - i1: P q1 - l1: P q1 - q1: P q1 - s1: P q1 - d1: P q1 - c1: P q1 - t1: P q1 - b1: P q1 - z1: P q1 - v1
    out = out & vbLf & "s1 -": P s1 - y1: P s1 - i1: P s1 - l1: P s1 - q1: P s1 - s1: P s1 - d1: P s1 - c1: P s1 - t1: P s1 - b1: P s1 - z1: P s1 - v1
    out = out & vbLf & "d1 -": P d1 - y1: P d1 - i1: P d1 - l1: P d1 - q1: P d1 - s1: P d1 - d1: P d1 - c1: P d1 - t1: P d1 - b1: P d1 - z1: P d1 - v1
    out = out & vbLf & "c1 -": P c1 - y1: P c1 - i1: P c1 - l1: P c1 - q1: P c1 - s1: P c1 - d1: P c1 - c1: P c1 - t1: P c1 - b1: P c1 - z1: P c1 - v1
    out = out & vbLf & "t1 -": P t1 - y1: P t1 - i1: P t1 - l1: P t1 - q1: P t1 - s1: P t1 - d1: P t1 - c1: P t1 - t1: P t1 - b1: P t1 - z1: P t1 - v1
    out = out & vbLf & "b1 -": P b1 - y1: P b1 - i1: P b1 - l1: P b1 - q1: P b1 - s1: P b1 - d1: P b1 - c1: P b1 - t1: P b1 - b1: P b1 - z1: P b1 - v1
    out = out & vbLf & "z1 -": P z1 - y1: P z1 - i1: P z1 - l1: P z1 - q1: P z1 - s1: P z1 - d1: P z1 - c1: P z1 - t1: P z1 - b1: P z1 - z1: P z1 - v1
    out = out & vbLf & "v1 -": P v1 - y1: P v1 - i1: P v1 - l1: P v1 - q1: P v1 - s1: P v1 - d1: P v1 - c1: P v1 - t1: P v1 - b1: P v1 - z1: P v1 - v1
    Typed_Sub1 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_Sub2() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y2 -": P y2 - y2: P y2 - i2: P y2 - l2: P y2 - q2: P y2 - s2: P y2 - d2: P y2 - c2: P y2 - t2: P y2 - b2: P y2 - z2: P y2 - v2
    out = out & vbLf & "i2 -": P i2 - y2: P i2 - i2: P i2 - l2: P i2 - q2: P i2 - s2: P i2 - d2: P i2 - c2: P i2 - t2: P i2 - b2: P i2 - z2: P i2 - v2
    out = out & vbLf & "l2 -": P l2 - y2: P l2 - i2: P l2 - l2: P l2 - q2: P l2 - s2: P l2 - d2: P l2 - c2: P l2 - t2: P l2 - b2: P l2 - z2: P l2 - v2
    out = out & vbLf & "q2 -": P q2 - y2: P q2 - i2: P q2 - l2: P q2 - q2: P q2 - s2: P q2 - d2: P q2 - c2: P q2 - t2: P q2 - b2: P q2 - z2: P q2 - v2
    out = out & vbLf & "s2 -": P s2 - y2: P s2 - i2: P s2 - l2: P s2 - q2: P s2 - s2: P s2 - d2: P s2 - c2: P s2 - t2: P s2 - b2: P s2 - z2: P s2 - v2
    out = out & vbLf & "d2 -": P d2 - y2: P d2 - i2: P d2 - l2: P d2 - q2: P d2 - s2: P d2 - d2: P d2 - c2: P d2 - t2: P d2 - b2: P d2 - z2: P d2 - v2
    out = out & vbLf & "c2 -": P c2 - y2: P c2 - i2: P c2 - l2: P c2 - q2: P c2 - s2: P c2 - d2: P c2 - c2: P c2 - t2: P c2 - b2: P c2 - z2: P c2 - v2
    out = out & vbLf & "t2 -": P t2 - y2: P t2 - i2: P t2 - l2: P t2 - q2: P t2 - s2: P t2 - d2: P t2 - c2: P t2 - t2: P t2 - b2: P t2 - z2: P t2 - v2
    out = out & vbLf & "b2 -": P b2 - y2: P b2 - i2: P b2 - l2: P b2 - q2: P b2 - s2: P b2 - d2: P b2 - c2: P b2 - t2: P b2 - b2: P b2 - z2: P b2 - v2
    out = out & vbLf & "z2 -": P z2 - y2: P z2 - i2: P z2 - l2: P z2 - q2: P z2 - s2: P z2 - d2: P z2 - c2: P z2 - t2: P z2 - b2: P z2 - z2: P z2 - v2
    out = out & vbLf & "v2 -": P v2 - y2: P v2 - i2: P v2 - l2: P v2 - q2: P v2 - s2: P v2 - d2: P v2 - c2: P v2 - t2: P v2 - b2: P v2 - z2: P v2 - v2
    Typed_Sub2 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_Mul1() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y1 *": P y1 * y1: P y1 * i1: P y1 * l1: P y1 * q1: P y1 * s1: P y1 * d1: P y1 * c1: P y1 * t1: P y1 * b1: P y1 * z1: P y1 * v1
    out = out & vbLf & "i1 *": P i1 * y1: P i1 * i1: P i1 * l1: P i1 * q1: P i1 * s1: P i1 * d1: P i1 * c1: P i1 * t1: P i1 * b1: P i1 * z1: P i1 * v1
    out = out & vbLf & "l1 *": P l1 * y1: P l1 * i1: P l1 * l1: P l1 * q1: P l1 * s1: P l1 * d1: P l1 * c1: P l1 * t1: P l1 * b1: P l1 * z1: P l1 * v1
    out = out & vbLf & "q1 *": P q1 * y1: P q1 * i1: P q1 * l1: P q1 * q1: P q1 * s1: P q1 * d1: P q1 * c1: P q1 * t1: P q1 * b1: P q1 * z1: P q1 * v1
    out = out & vbLf & "s1 *": P s1 * y1: P s1 * i1: P s1 * l1: P s1 * q1: P s1 * s1: P s1 * d1: P s1 * c1: P s1 * t1: P s1 * b1: P s1 * z1: P s1 * v1
    out = out & vbLf & "d1 *": P d1 * y1: P d1 * i1: P d1 * l1: P d1 * q1: P d1 * s1: P d1 * d1: P d1 * c1: P d1 * t1: P d1 * b1: P d1 * z1: P d1 * v1
    out = out & vbLf & "c1 *": P c1 * y1: P c1 * i1: P c1 * l1: P c1 * q1: P c1 * s1: P c1 * d1: P c1 * c1: P c1 * t1: P c1 * b1: P c1 * z1: P c1 * v1
    out = out & vbLf & "t1 *": P t1 * y1: P t1 * i1: P t1 * l1: P t1 * q1: P t1 * s1: P t1 * d1: P t1 * c1: P t1 * t1: P t1 * b1: P t1 * z1: P t1 * v1
    out = out & vbLf & "b1 *": P b1 * y1: P b1 * i1: P b1 * l1: P b1 * q1: P b1 * s1: P b1 * d1: P b1 * c1: P b1 * t1: P b1 * b1: P b1 * z1: P b1 * v1
    out = out & vbLf & "z1 *": P z1 * y1: P z1 * i1: P z1 * l1: P z1 * q1: P z1 * s1: P z1 * d1: P z1 * c1: P z1 * t1: P z1 * b1: P z1 * z1: P z1 * v1
    out = out & vbLf & "v1 *": P v1 * y1: P v1 * i1: P v1 * l1: P v1 * q1: P v1 * s1: P v1 * d1: P v1 * c1: P v1 * t1: P v1 * b1: P v1 * z1: P v1 * v1
    Typed_Mul1 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_Mul2() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y2 *": P y2 * y2: P y2 * i2: P y2 * l2: P y2 * q2: P y2 * s2: P y2 * d2: P y2 * c2: P y2 * t2: P y2 * b2: P y2 * z2: P y2 * v2
    out = out & vbLf & "i2 *": P i2 * y2: P i2 * i2: P i2 * l2: P i2 * q2: P i2 * s2: P i2 * d2: P i2 * c2: P i2 * t2: P i2 * b2: P i2 * z2: P i2 * v2
    out = out & vbLf & "l2 *": P l2 * y2: P l2 * i2: P l2 * l2: P l2 * q2: P l2 * s2: P l2 * d2: P l2 * c2: P l2 * t2: P l2 * b2: P l2 * z2: P l2 * v2
    out = out & vbLf & "q2 *": P q2 * y2: P q2 * i2: P q2 * l2: P q2 * q2: P q2 * s2: P q2 * d2: P q2 * c2: P q2 * t2: P q2 * b2: P q2 * z2: P q2 * v2
    out = out & vbLf & "s2 *": P s2 * y2: P s2 * i2: P s2 * l2: P s2 * q2: P s2 * s2: P s2 * d2: P s2 * c2: P s2 * t2: P s2 * b2: P s2 * z2: P s2 * v2
    out = out & vbLf & "d2 *": P d2 * y2: P d2 * i2: P d2 * l2: P d2 * q2: P d2 * s2: P d2 * d2: P d2 * c2: P d2 * t2: P d2 * b2: P d2 * z2: P d2 * v2
    out = out & vbLf & "c2 *": P c2 * y2: P c2 * i2: P c2 * l2: P c2 * q2: P c2 * s2: P c2 * d2: P c2 * c2: P c2 * t2: P c2 * b2: P c2 * z2: P c2 * v2
    out = out & vbLf & "t2 *": P t2 * y2: P t2 * i2: P t2 * l2: P t2 * q2: P t2 * s2: P t2 * d2: P t2 * c2: P t2 * t2: P t2 * b2: P t2 * z2: P t2 * v2
    out = out & vbLf & "b2 *": P b2 * y2: P b2 * i2: P b2 * l2: P b2 * q2: P b2 * s2: P b2 * d2: P b2 * c2: P b2 * t2: P b2 * b2: P b2 * z2: P b2 * v2
    out = out & vbLf & "z2 *": P z2 * y2: P z2 * i2: P z2 * l2: P z2 * q2: P z2 * s2: P z2 * d2: P z2 * c2: P z2 * t2: P z2 * b2: P z2 * z2: P z2 * v2
    out = out & vbLf & "v2 *": P v2 * y2: P v2 * i2: P v2 * l2: P v2 * q2: P v2 * s2: P v2 * d2: P v2 * c2: P v2 * t2: P v2 * b2: P v2 * z2: P v2 * v2
    Typed_Mul2 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_Div1() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y1 /": P y1 / y1: P y1 / i1: P y1 / l1: P y1 / q1: P y1 / s1: P y1 / d1: P y1 / c1: P y1 / t1: P y1 / b1: P y1 / z1: P y1 / v1
    out = out & vbLf & "i1 /": P i1 / y1: P i1 / i1: P i1 / l1: P i1 / q1: P i1 / s1: P i1 / d1: P i1 / c1: P i1 / t1: P i1 / b1: P i1 / z1: P i1 / v1
    out = out & vbLf & "l1 /": P l1 / y1: P l1 / i1: P l1 / l1: P l1 / q1: P l1 / s1: P l1 / d1: P l1 / c1: P l1 / t1: P l1 / b1: P l1 / z1: P l1 / v1
    out = out & vbLf & "q1 /": P q1 / y1: P q1 / i1: P q1 / l1: P q1 / q1: P q1 / s1: P q1 / d1: P q1 / c1: P q1 / t1: P q1 / b1: P q1 / z1: P q1 / v1
    out = out & vbLf & "s1 /": P s1 / y1: P s1 / i1: P s1 / l1: P s1 / q1: P s1 / s1: P s1 / d1: P s1 / c1: P s1 / t1: P s1 / b1: P s1 / z1: P s1 / v1
    out = out & vbLf & "d1 /": P d1 / y1: P d1 / i1: P d1 / l1: P d1 / q1: P d1 / s1: P d1 / d1: P d1 / c1: P d1 / t1: P d1 / b1: P d1 / z1: P d1 / v1
    out = out & vbLf & "c1 /": P c1 / y1: P c1 / i1: P c1 / l1: P c1 / q1: P c1 / s1: P c1 / d1: P c1 / c1: P c1 / t1: P c1 / b1: P c1 / z1: P c1 / v1
    out = out & vbLf & "t1 /": P t1 / y1: P t1 / i1: P t1 / l1: P t1 / q1: P t1 / s1: P t1 / d1: P t1 / c1: P t1 / t1: P t1 / b1: P t1 / z1: P t1 / v1
    out = out & vbLf & "b1 /": P b1 / y1: P b1 / i1: P b1 / l1: P b1 / q1: P b1 / s1: P b1 / d1: P b1 / c1: P b1 / t1: P b1 / b1: P b1 / z1: P b1 / v1
    out = out & vbLf & "z1 /": P z1 / y1: P z1 / i1: P z1 / l1: P z1 / q1: P z1 / s1: P z1 / d1: P z1 / c1: P z1 / t1: P z1 / b1: P z1 / z1: P z1 / v1
    out = out & vbLf & "v1 /": P v1 / y1: P v1 / i1: P v1 / l1: P v1 / q1: P v1 / s1: P v1 / d1: P v1 / c1: P v1 / t1: P v1 / b1: P v1 / z1: P v1 / v1
    Typed_Div1 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_Div2() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y2 /": P y2 / y2: P y2 / i2: P y2 / l2: P y2 / q2: P y2 / s2: P y2 / d2: P y2 / c2: P y2 / t2: P y2 / b2: P y2 / z2: P y2 / v2
    out = out & vbLf & "i2 /": P i2 / y2: P i2 / i2: P i2 / l2: P i2 / q2: P i2 / s2: P i2 / d2: P i2 / c2: P i2 / t2: P i2 / b2: P i2 / z2: P i2 / v2
    out = out & vbLf & "l2 /": P l2 / y2: P l2 / i2: P l2 / l2: P l2 / q2: P l2 / s2: P l2 / d2: P l2 / c2: P l2 / t2: P l2 / b2: P l2 / z2: P l2 / v2
    out = out & vbLf & "q2 /": P q2 / y2: P q2 / i2: P q2 / l2: P q2 / q2: P q2 / s2: P q2 / d2: P q2 / c2: P q2 / t2: P q2 / b2: P q2 / z2: P q2 / v2
    out = out & vbLf & "s2 /": P s2 / y2: P s2 / i2: P s2 / l2: P s2 / q2: P s2 / s2: P s2 / d2: P s2 / c2: P s2 / t2: P s2 / b2: P s2 / z2: P s2 / v2
    out = out & vbLf & "d2 /": P d2 / y2: P d2 / i2: P d2 / l2: P d2 / q2: P d2 / s2: P d2 / d2: P d2 / c2: P d2 / t2: P d2 / b2: P d2 / z2: P d2 / v2
    out = out & vbLf & "c2 /": P c2 / y2: P c2 / i2: P c2 / l2: P c2 / q2: P c2 / s2: P c2 / d2: P c2 / c2: P c2 / t2: P c2 / b2: P c2 / z2: P c2 / v2
    out = out & vbLf & "t2 /": P t2 / y2: P t2 / i2: P t2 / l2: P t2 / q2: P t2 / s2: P t2 / d2: P t2 / c2: P t2 / t2: P t2 / b2: P t2 / z2: P t2 / v2
    out = out & vbLf & "b2 /": P b2 / y2: P b2 / i2: P b2 / l2: P b2 / q2: P b2 / s2: P b2 / d2: P b2 / c2: P b2 / t2: P b2 / b2: P b2 / z2: P b2 / v2
    out = out & vbLf & "z2 /": P z2 / y2: P z2 / i2: P z2 / l2: P z2 / q2: P z2 / s2: P z2 / d2: P z2 / c2: P z2 / t2: P z2 / b2: P z2 / z2: P z2 / v2
    out = out & vbLf & "v2 /": P v2 / y2: P v2 / i2: P v2 / l2: P v2 / q2: P v2 / s2: P v2 / d2: P v2 / c2: P v2 / t2: P v2 / b2: P v2 / z2: P v2 / v2
    Typed_Div2 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_Int1() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y1 \": P y1 \ y1: P y1 \ i1: P y1 \ l1: P y1 \ q1: P y1 \ s1: P y1 \ d1: P y1 \ c1: P y1 \ t1: P y1 \ b1: P y1 \ z1: P y1 \ v1
    out = out & vbLf & "i1 \": P i1 \ y1: P i1 \ i1: P i1 \ l1: P i1 \ q1: P i1 \ s1: P i1 \ d1: P i1 \ c1: P i1 \ t1: P i1 \ b1: P i1 \ z1: P i1 \ v1
    out = out & vbLf & "l1 \": P l1 \ y1: P l1 \ i1: P l1 \ l1: P l1 \ q1: P l1 \ s1: P l1 \ d1: P l1 \ c1: P l1 \ t1: P l1 \ b1: P l1 \ z1: P l1 \ v1
    out = out & vbLf & "q1 \": P q1 \ y1: P q1 \ i1: P q1 \ l1: P q1 \ q1: P q1 \ s1: P q1 \ d1: P q1 \ c1: P q1 \ t1: P q1 \ b1: P q1 \ z1: P q1 \ v1
    out = out & vbLf & "s1 \": P s1 \ y1: P s1 \ i1: P s1 \ l1: P s1 \ q1: P s1 \ s1: P s1 \ d1: P s1 \ c1: P s1 \ t1: P s1 \ b1: P s1 \ z1: P s1 \ v1
    out = out & vbLf & "d1 \": P d1 \ y1: P d1 \ i1: P d1 \ l1: P d1 \ q1: P d1 \ s1: P d1 \ d1: P d1 \ c1: P d1 \ t1: P d1 \ b1: P d1 \ z1: P d1 \ v1
    out = out & vbLf & "c1 \": P c1 \ y1: P c1 \ i1: P c1 \ l1: P c1 \ q1: P c1 \ s1: P c1 \ d1: P c1 \ c1: P c1 \ t1: P c1 \ b1: P c1 \ z1: P c1 \ v1
    out = out & vbLf & "t1 \": P t1 \ y1: P t1 \ i1: P t1 \ l1: P t1 \ q1: P t1 \ s1: P t1 \ d1: P t1 \ c1: P t1 \ t1: P t1 \ b1: P t1 \ z1: P t1 \ v1
    out = out & vbLf & "b1 \": P b1 \ y1: P b1 \ i1: P b1 \ l1: P b1 \ q1: P b1 \ s1: P b1 \ d1: P b1 \ c1: P b1 \ t1: P b1 \ b1: P b1 \ z1: P b1 \ v1
    out = out & vbLf & "z1 \": P z1 \ y1: P z1 \ i1: P z1 \ l1: P z1 \ q1: P z1 \ s1: P z1 \ d1: P z1 \ c1: P z1 \ t1: P z1 \ b1: P z1 \ z1: P z1 \ v1
    out = out & vbLf & "v1 \": P v1 \ y1: P v1 \ i1: P v1 \ l1: P v1 \ q1: P v1 \ s1: P v1 \ d1: P v1 \ c1: P v1 \ t1: P v1 \ b1: P v1 \ z1: P v1 \ v1
    Typed_Int1 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_Int2() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y2 \": P y2 \ y2: P y2 \ i2: P y2 \ l2: P y2 \ q2: P y2 \ s2: P y2 \ d2: P y2 \ c2: P y2 \ t2: P y2 \ b2: P y2 \ z2: P y2 \ v2
    out = out & vbLf & "i2 \": P i2 \ y2: P i2 \ i2: P i2 \ l2: P i2 \ q2: P i2 \ s2: P i2 \ d2: P i2 \ c2: P i2 \ t2: P i2 \ b2: P i2 \ z2: P i2 \ v2
    out = out & vbLf & "l2 \": P l2 \ y2: P l2 \ i2: P l2 \ l2: P l2 \ q2: P l2 \ s2: P l2 \ d2: P l2 \ c2: P l2 \ t2: P l2 \ b2: P l2 \ z2: P l2 \ v2
    out = out & vbLf & "q2 \": P q2 \ y2: P q2 \ i2: P q2 \ l2: P q2 \ q2: P q2 \ s2: P q2 \ d2: P q2 \ c2: P q2 \ t2: P q2 \ b2: P q2 \ z2: P q2 \ v2
    out = out & vbLf & "s2 \": P s2 \ y2: P s2 \ i2: P s2 \ l2: P s2 \ q2: P s2 \ s2: P s2 \ d2: P s2 \ c2: P s2 \ t2: P s2 \ b2: P s2 \ z2: P s2 \ v2
    out = out & vbLf & "d2 \": P d2 \ y2: P d2 \ i2: P d2 \ l2: P d2 \ q2: P d2 \ s2: P d2 \ d2: P d2 \ c2: P d2 \ t2: P d2 \ b2: P d2 \ z2: P d2 \ v2
    out = out & vbLf & "c2 \": P c2 \ y2: P c2 \ i2: P c2 \ l2: P c2 \ q2: P c2 \ s2: P c2 \ d2: P c2 \ c2: P c2 \ t2: P c2 \ b2: P c2 \ z2: P c2 \ v2
    out = out & vbLf & "t2 \": P t2 \ y2: P t2 \ i2: P t2 \ l2: P t2 \ q2: P t2 \ s2: P t2 \ d2: P t2 \ c2: P t2 \ t2: P t2 \ b2: P t2 \ z2: P t2 \ v2
    out = out & vbLf & "b2 \": P b2 \ y2: P b2 \ i2: P b2 \ l2: P b2 \ q2: P b2 \ s2: P b2 \ d2: P b2 \ c2: P b2 \ t2: P b2 \ b2: P b2 \ z2: P b2 \ v2
    out = out & vbLf & "z2 \": P z2 \ y2: P z2 \ i2: P z2 \ l2: P z2 \ q2: P z2 \ s2: P z2 \ d2: P z2 \ c2: P z2 \ t2: P z2 \ b2: P z2 \ z2: P z2 \ v2
    out = out & vbLf & "v2 \": P v2 \ y2: P v2 \ i2: P v2 \ l2: P v2 \ q2: P v2 \ s2: P v2 \ d2: P v2 \ c2: P v2 \ t2: P v2 \ b2: P v2 \ z2: P v2 \ v2
    Typed_Int2 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_Mod1() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y1 Mod": P y1 Mod y1: P y1 Mod i1: P y1 Mod l1: P y1 Mod q1: P y1 Mod s1: P y1 Mod d1: P y1 Mod c1: P y1 Mod t1: P y1 Mod b1: P y1 Mod z1: P y1 Mod v1
    out = out & vbLf & "i1 Mod": P i1 Mod y1: P i1 Mod i1: P i1 Mod l1: P i1 Mod q1: P i1 Mod s1: P i1 Mod d1: P i1 Mod c1: P i1 Mod t1: P i1 Mod b1: P i1 Mod z1: P i1 Mod v1
    out = out & vbLf & "l1 Mod": P l1 Mod y1: P l1 Mod i1: P l1 Mod l1: P l1 Mod q1: P l1 Mod s1: P l1 Mod d1: P l1 Mod c1: P l1 Mod t1: P l1 Mod b1: P l1 Mod z1: P l1 Mod v1
    out = out & vbLf & "q1 Mod": P q1 Mod y1: P q1 Mod i1: P q1 Mod l1: P q1 Mod q1: P q1 Mod s1: P q1 Mod d1: P q1 Mod c1: P q1 Mod t1: P q1 Mod b1: P q1 Mod z1: P q1 Mod v1
    out = out & vbLf & "s1 Mod": P s1 Mod y1: P s1 Mod i1: P s1 Mod l1: P s1 Mod q1: P s1 Mod s1: P s1 Mod d1: P s1 Mod c1: P s1 Mod t1: P s1 Mod b1: P s1 Mod z1: P s1 Mod v1
    out = out & vbLf & "d1 Mod": P d1 Mod y1: P d1 Mod i1: P d1 Mod l1: P d1 Mod q1: P d1 Mod s1: P d1 Mod d1: P d1 Mod c1: P d1 Mod t1: P d1 Mod b1: P d1 Mod z1: P d1 Mod v1
    out = out & vbLf & "c1 Mod": P c1 Mod y1: P c1 Mod i1: P c1 Mod l1: P c1 Mod q1: P c1 Mod s1: P c1 Mod d1: P c1 Mod c1: P c1 Mod t1: P c1 Mod b1: P c1 Mod z1: P c1 Mod v1
    out = out & vbLf & "t1 Mod": P t1 Mod y1: P t1 Mod i1: P t1 Mod l1: P t1 Mod q1: P t1 Mod s1: P t1 Mod d1: P t1 Mod c1: P t1 Mod t1: P t1 Mod b1: P t1 Mod z1: P t1 Mod v1
    out = out & vbLf & "b1 Mod": P b1 Mod y1: P b1 Mod i1: P b1 Mod l1: P b1 Mod q1: P b1 Mod s1: P b1 Mod d1: P b1 Mod c1: P b1 Mod t1: P b1 Mod b1: P b1 Mod z1: P b1 Mod v1
    out = out & vbLf & "z1 Mod": P z1 Mod y1: P z1 Mod i1: P z1 Mod l1: P z1 Mod q1: P z1 Mod s1: P z1 Mod d1: P z1 Mod c1: P z1 Mod t1: P z1 Mod b1: P z1 Mod z1: P z1 Mod v1
    out = out & vbLf & "v1 Mod": P v1 Mod y1: P v1 Mod i1: P v1 Mod l1: P v1 Mod q1: P v1 Mod s1: P v1 Mod d1: P v1 Mod c1: P v1 Mod t1: P v1 Mod b1: P v1 Mod z1: P v1 Mod v1
    Typed_Mod1 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_Mod2() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y2 Mod": P y2 Mod y2: P y2 Mod i2: P y2 Mod l2: P y2 Mod q2: P y2 Mod s2: P y2 Mod d2: P y2 Mod c2: P y2 Mod t2: P y2 Mod b2: P y2 Mod z2: P y2 Mod v2
    out = out & vbLf & "i2 Mod": P i2 Mod y2: P i2 Mod i2: P i2 Mod l2: P i2 Mod q2: P i2 Mod s2: P i2 Mod d2: P i2 Mod c2: P i2 Mod t2: P i2 Mod b2: P i2 Mod z2: P i2 Mod v2
    out = out & vbLf & "l2 Mod": P l2 Mod y2: P l2 Mod i2: P l2 Mod l2: P l2 Mod q2: P l2 Mod s2: P l2 Mod d2: P l2 Mod c2: P l2 Mod t2: P l2 Mod b2: P l2 Mod z2: P l2 Mod v2
    out = out & vbLf & "q2 Mod": P q2 Mod y2: P q2 Mod i2: P q2 Mod l2: P q2 Mod q2: P q2 Mod s2: P q2 Mod d2: P q2 Mod c2: P q2 Mod t2: P q2 Mod b2: P q2 Mod z2: P q2 Mod v2
    out = out & vbLf & "s2 Mod": P s2 Mod y2: P s2 Mod i2: P s2 Mod l2: P s2 Mod q2: P s2 Mod s2: P s2 Mod d2: P s2 Mod c2: P s2 Mod t2: P s2 Mod b2: P s2 Mod z2: P s2 Mod v2
    out = out & vbLf & "d2 Mod": P d2 Mod y2: P d2 Mod i2: P d2 Mod l2: P d2 Mod q2: P d2 Mod s2: P d2 Mod d2: P d2 Mod c2: P d2 Mod t2: P d2 Mod b2: P d2 Mod z2: P d2 Mod v2
    out = out & vbLf & "c2 Mod": P c2 Mod y2: P c2 Mod i2: P c2 Mod l2: P c2 Mod q2: P c2 Mod s2: P c2 Mod d2: P c2 Mod c2: P c2 Mod t2: P c2 Mod b2: P c2 Mod z2: P c2 Mod v2
    out = out & vbLf & "t2 Mod": P t2 Mod y2: P t2 Mod i2: P t2 Mod l2: P t2 Mod q2: P t2 Mod s2: P t2 Mod d2: P t2 Mod c2: P t2 Mod t2: P t2 Mod b2: P t2 Mod z2: P t2 Mod v2
    out = out & vbLf & "b2 Mod": P b2 Mod y2: P b2 Mod i2: P b2 Mod l2: P b2 Mod q2: P b2 Mod s2: P b2 Mod d2: P b2 Mod c2: P b2 Mod t2: P b2 Mod b2: P b2 Mod z2: P b2 Mod v2
    out = out & vbLf & "z2 Mod": P z2 Mod y2: P z2 Mod i2: P z2 Mod l2: P z2 Mod q2: P z2 Mod s2: P z2 Mod d2: P z2 Mod c2: P z2 Mod t2: P z2 Mod b2: P z2 Mod z2: P z2 Mod v2
    out = out & vbLf & "v2 Mod": P v2 Mod y2: P v2 Mod i2: P v2 Mod l2: P v2 Mod q2: P v2 Mod s2: P v2 Mod d2: P v2 Mod c2: P v2 Mod t2: P v2 Mod b2: P v2 Mod z2: P v2 Mod v2
    Typed_Mod2 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_Pow1() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y1 ^": P y1 ^ y1: P y1 ^ i1: P y1 ^ l1: P y1 ^ q1: P y1 ^ s1: P y1 ^ d1: P y1 ^ c1: P y1 ^ t1: P y1 ^ b1: P y1 ^ z1: P y1 ^ v1
    out = out & vbLf & "i1 ^": P i1 ^ y1: P i1 ^ i1: P i1 ^ l1: P i1 ^ q1: P i1 ^ s1: P i1 ^ d1: P i1 ^ c1: P i1 ^ t1: P i1 ^ b1: P i1 ^ z1: P i1 ^ v1
    out = out & vbLf & "l1 ^": P l1 ^ y1: P l1 ^ i1: P l1 ^ l1: P l1 ^ q1: P l1 ^ s1: P l1 ^ d1: P l1 ^ c1: P l1 ^ t1: P l1 ^ b1: P l1 ^ z1: P l1 ^ v1
    out = out & vbLf & "q1 ^": P q1 ^ y1: P q1 ^ i1: P q1 ^ l1: P q1 ^ q1: P q1 ^ s1: P q1 ^ d1: P q1 ^ c1: P q1 ^ t1: P q1 ^ b1: P q1 ^ z1: P q1 ^ v1
    out = out & vbLf & "s1 ^": P s1 ^ y1: P s1 ^ i1: P s1 ^ l1: P s1 ^ q1: P s1 ^ s1: P s1 ^ d1: P s1 ^ c1: P s1 ^ t1: P s1 ^ b1: P s1 ^ z1: P s1 ^ v1
    out = out & vbLf & "d1 ^": P d1 ^ y1: P d1 ^ i1: P d1 ^ l1: P d1 ^ q1: P d1 ^ s1: P d1 ^ d1: P d1 ^ c1: P d1 ^ t1: P d1 ^ b1: P d1 ^ z1: P d1 ^ v1
    out = out & vbLf & "c1 ^": P c1 ^ y1: P c1 ^ i1: P c1 ^ l1: P c1 ^ q1: P c1 ^ s1: P c1 ^ d1: P c1 ^ c1: P c1 ^ t1: P c1 ^ b1: P c1 ^ z1: P c1 ^ v1
    out = out & vbLf & "t1 ^": P t1 ^ y1: P t1 ^ i1: P t1 ^ l1: P t1 ^ q1: P t1 ^ s1: P t1 ^ d1: P t1 ^ c1: P t1 ^ t1: P t1 ^ b1: P t1 ^ z1: P t1 ^ v1
    out = out & vbLf & "b1 ^": P b1 ^ y1: P b1 ^ i1: P b1 ^ l1: P b1 ^ q1: P b1 ^ s1: P b1 ^ d1: P b1 ^ c1: P b1 ^ t1: P b1 ^ b1: P b1 ^ z1: P b1 ^ v1
    out = out & vbLf & "z1 ^": P z1 ^ y1: P z1 ^ i1: P z1 ^ l1: P z1 ^ q1: P z1 ^ s1: P z1 ^ d1: P z1 ^ c1: P z1 ^ t1: P z1 ^ b1: P z1 ^ z1: P z1 ^ v1
    out = out & vbLf & "v1 ^": P v1 ^ y1: P v1 ^ i1: P v1 ^ l1: P v1 ^ q1: P v1 ^ s1: P v1 ^ d1: P v1 ^ c1: P v1 ^ t1: P v1 ^ b1: P v1 ^ z1: P v1 ^ v1
    Typed_Pow1 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_Pow2() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y2 ^": P y2 ^ y2: P y2 ^ i2: P y2 ^ l2: P y2 ^ q2: P y2 ^ s2: P y2 ^ d2: P y2 ^ c2: P y2 ^ t2: P y2 ^ b2: P y2 ^ z2: P y2 ^ v2
    out = out & vbLf & "i2 ^": P i2 ^ y2: P i2 ^ i2: P i2 ^ l2: P i2 ^ q2: P i2 ^ s2: P i2 ^ d2: P i2 ^ c2: P i2 ^ t2: P i2 ^ b2: P i2 ^ z2: P i2 ^ v2
    out = out & vbLf & "l2 ^": P l2 ^ y2: P l2 ^ i2: P l2 ^ l2: P l2 ^ q2: P l2 ^ s2: P l2 ^ d2: P l2 ^ c2: P l2 ^ t2: P l2 ^ b2: P l2 ^ z2: P l2 ^ v2
    out = out & vbLf & "q2 ^": P q2 ^ y2: P q2 ^ i2: P q2 ^ l2: P q2 ^ q2: P q2 ^ s2: P q2 ^ d2: P q2 ^ c2: P q2 ^ t2: P q2 ^ b2: P q2 ^ z2: P q2 ^ v2
    out = out & vbLf & "s2 ^": P s2 ^ y2: P s2 ^ i2: P s2 ^ l2: P s2 ^ q2: P s2 ^ s2: P s2 ^ d2: P s2 ^ c2: P s2 ^ t2: P s2 ^ b2: P s2 ^ z2: P s2 ^ v2
    out = out & vbLf & "d2 ^": P d2 ^ y2: P d2 ^ i2: P d2 ^ l2: P d2 ^ q2: P d2 ^ s2: P d2 ^ d2: P d2 ^ c2: P d2 ^ t2: P d2 ^ b2: P d2 ^ z2: P d2 ^ v2
    out = out & vbLf & "c2 ^": P c2 ^ y2: P c2 ^ i2: P c2 ^ l2: P c2 ^ q2: P c2 ^ s2: P c2 ^ d2: P c2 ^ c2: P c2 ^ t2: P c2 ^ b2: P c2 ^ z2: P c2 ^ v2
    out = out & vbLf & "t2 ^": P t2 ^ y2: P t2 ^ i2: P t2 ^ l2: P t2 ^ q2: P t2 ^ s2: P t2 ^ d2: P t2 ^ c2: P t2 ^ t2: P t2 ^ b2: P t2 ^ z2: P t2 ^ v2
    out = out & vbLf & "b2 ^": P b2 ^ y2: P b2 ^ i2: P b2 ^ l2: P b2 ^ q2: P b2 ^ s2: P b2 ^ d2: P b2 ^ c2: P b2 ^ t2: P b2 ^ b2: P b2 ^ z2: P b2 ^ v2
    out = out & vbLf & "z2 ^": P z2 ^ y2: P z2 ^ i2: P z2 ^ l2: P z2 ^ q2: P z2 ^ s2: P z2 ^ d2: P z2 ^ c2: P z2 ^ t2: P z2 ^ b2: P z2 ^ z2: P z2 ^ v2
    out = out & vbLf & "v2 ^": P v2 ^ y2: P v2 ^ i2: P v2 ^ l2: P v2 ^ q2: P v2 ^ s2: P v2 ^ d2: P v2 ^ c2: P v2 ^ t2: P v2 ^ b2: P v2 ^ z2: P v2 ^ v2
    Typed_Pow2 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_Cat1() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y1 &": P y1 & y1: P y1 & i1: P y1 & l1: P y1 & q1: P y1 & s1: P y1 & d1: P y1 & c1: P y1 & t1: P y1 & b1: P y1 & z1: P y1 & v1
    out = out & vbLf & "i1 &": P i1 & y1: P i1 & i1: P i1 & l1: P i1 & q1: P i1 & s1: P i1 & d1: P i1 & c1: P i1 & t1: P i1 & b1: P i1 & z1: P i1 & v1
    out = out & vbLf & "l1 &": P l1 & y1: P l1 & i1: P l1 & l1: P l1 & q1: P l1 & s1: P l1 & d1: P l1 & c1: P l1 & t1: P l1 & b1: P l1 & z1: P l1 & v1
    out = out & vbLf & "q1 &": P q1 & y1: P q1 & i1: P q1 & l1: P q1 & q1: P q1 & s1: P q1 & d1: P q1 & c1: P q1 & t1: P q1 & b1: P q1 & z1: P q1 & v1
    out = out & vbLf & "s1 &": P s1 & y1: P s1 & i1: P s1 & l1: P s1 & q1: P s1 & s1: P s1 & d1: P s1 & c1: P s1 & t1: P s1 & b1: P s1 & z1: P s1 & v1
    out = out & vbLf & "d1 &": P d1 & y1: P d1 & i1: P d1 & l1: P d1 & q1: P d1 & s1: P d1 & d1: P d1 & c1: P d1 & t1: P d1 & b1: P d1 & z1: P d1 & v1
    out = out & vbLf & "c1 &": P c1 & y1: P c1 & i1: P c1 & l1: P c1 & q1: P c1 & s1: P c1 & d1: P c1 & c1: P c1 & t1: P c1 & b1: P c1 & z1: P c1 & v1
    out = out & vbLf & "t1 &": P t1 & y1: P t1 & i1: P t1 & l1: P t1 & q1: P t1 & s1: P t1 & d1: P t1 & c1: P t1 & t1: P t1 & b1: P t1 & z1: P t1 & v1
    out = out & vbLf & "b1 &": P b1 & y1: P b1 & i1: P b1 & l1: P b1 & q1: P b1 & s1: P b1 & d1: P b1 & c1: P b1 & t1: P b1 & b1: P b1 & z1: P b1 & v1
    out = out & vbLf & "z1 &": P z1 & y1: P z1 & i1: P z1 & l1: P z1 & q1: P z1 & s1: P z1 & d1: P z1 & c1: P z1 & t1: P z1 & b1: P z1 & z1: P z1 & v1
    out = out & vbLf & "v1 &": P v1 & y1: P v1 & i1: P v1 & l1: P v1 & q1: P v1 & s1: P v1 & d1: P v1 & c1: P v1 & t1: P v1 & b1: P v1 & z1: P v1 & v1
    Typed_Cat1 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_Cat2() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y2 &": P y2 & y2: P y2 & i2: P y2 & l2: P y2 & q2: P y2 & s2: P y2 & d2: P y2 & c2: P y2 & t2: P y2 & b2: P y2 & z2: P y2 & v2
    out = out & vbLf & "i2 &": P i2 & y2: P i2 & i2: P i2 & l2: P i2 & q2: P i2 & s2: P i2 & d2: P i2 & c2: P i2 & t2: P i2 & b2: P i2 & z2: P i2 & v2
    out = out & vbLf & "l2 &": P l2 & y2: P l2 & i2: P l2 & l2: P l2 & q2: P l2 & s2: P l2 & d2: P l2 & c2: P l2 & t2: P l2 & b2: P l2 & z2: P l2 & v2
    out = out & vbLf & "q2 &": P q2 & y2: P q2 & i2: P q2 & l2: P q2 & q2: P q2 & s2: P q2 & d2: P q2 & c2: P q2 & t2: P q2 & b2: P q2 & z2: P q2 & v2
    out = out & vbLf & "s2 &": P s2 & y2: P s2 & i2: P s2 & l2: P s2 & q2: P s2 & s2: P s2 & d2: P s2 & c2: P s2 & t2: P s2 & b2: P s2 & z2: P s2 & v2
    out = out & vbLf & "d2 &": P d2 & y2: P d2 & i2: P d2 & l2: P d2 & q2: P d2 & s2: P d2 & d2: P d2 & c2: P d2 & t2: P d2 & b2: P d2 & z2: P d2 & v2
    out = out & vbLf & "c2 &": P c2 & y2: P c2 & i2: P c2 & l2: P c2 & q2: P c2 & s2: P c2 & d2: P c2 & c2: P c2 & t2: P c2 & b2: P c2 & z2: P c2 & v2
    out = out & vbLf & "t2 &": P t2 & y2: P t2 & i2: P t2 & l2: P t2 & q2: P t2 & s2: P t2 & d2: P t2 & c2: P t2 & t2: P t2 & b2: P t2 & z2: P t2 & v2
    out = out & vbLf & "b2 &": P b2 & y2: P b2 & i2: P b2 & l2: P b2 & q2: P b2 & s2: P b2 & d2: P b2 & c2: P b2 & t2: P b2 & b2: P b2 & z2: P b2 & v2
    out = out & vbLf & "z2 &": P z2 & y2: P z2 & i2: P z2 & l2: P z2 & q2: P z2 & s2: P z2 & d2: P z2 & c2: P z2 & t2: P z2 & b2: P z2 & z2: P z2 & v2
    out = out & vbLf & "v2 &": P v2 & y2: P v2 & i2: P v2 & l2: P v2 & q2: P v2 & s2: P v2 & d2: P v2 & c2: P v2 & t2: P v2 & b2: P v2 & z2: P v2 & v2
    Typed_Cat2 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_Eq1() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y1 =": P y1 = y1: P y1 = i1: P y1 = l1: P y1 = q1: P y1 = s1: P y1 = d1: P y1 = c1: P y1 = t1: P y1 = b1: P y1 = z1: P y1 = v1
    out = out & vbLf & "i1 =": P i1 = y1: P i1 = i1: P i1 = l1: P i1 = q1: P i1 = s1: P i1 = d1: P i1 = c1: P i1 = t1: P i1 = b1: P i1 = z1: P i1 = v1
    out = out & vbLf & "l1 =": P l1 = y1: P l1 = i1: P l1 = l1: P l1 = q1: P l1 = s1: P l1 = d1: P l1 = c1: P l1 = t1: P l1 = b1: P l1 = z1: P l1 = v1
    out = out & vbLf & "q1 =": P q1 = y1: P q1 = i1: P q1 = l1: P q1 = q1: P q1 = s1: P q1 = d1: P q1 = c1: P q1 = t1: P q1 = b1: P q1 = z1: P q1 = v1
    out = out & vbLf & "s1 =": P s1 = y1: P s1 = i1: P s1 = l1: P s1 = q1: P s1 = s1: P s1 = d1: P s1 = c1: P s1 = t1: P s1 = b1: P s1 = z1: P s1 = v1
    out = out & vbLf & "d1 =": P d1 = y1: P d1 = i1: P d1 = l1: P d1 = q1: P d1 = s1: P d1 = d1: P d1 = c1: P d1 = t1: P d1 = b1: P d1 = z1: P d1 = v1
    out = out & vbLf & "c1 =": P c1 = y1: P c1 = i1: P c1 = l1: P c1 = q1: P c1 = s1: P c1 = d1: P c1 = c1: P c1 = t1: P c1 = b1: P c1 = z1: P c1 = v1
    out = out & vbLf & "t1 =": P t1 = y1: P t1 = i1: P t1 = l1: P t1 = q1: P t1 = s1: P t1 = d1: P t1 = c1: P t1 = t1: P t1 = b1: P t1 = z1: P t1 = v1
    out = out & vbLf & "b1 =": P b1 = y1: P b1 = i1: P b1 = l1: P b1 = q1: P b1 = s1: P b1 = d1: P b1 = c1: P b1 = t1: P b1 = b1: P b1 = z1: P b1 = v1
    out = out & vbLf & "z1 =": P z1 = y1: P z1 = i1: P z1 = l1: P z1 = q1: P z1 = s1: P z1 = d1: P z1 = c1: P z1 = t1: P z1 = b1: P z1 = z1: P z1 = v1
    out = out & vbLf & "v1 =": P v1 = y1: P v1 = i1: P v1 = l1: P v1 = q1: P v1 = s1: P v1 = d1: P v1 = c1: P v1 = t1: P v1 = b1: P v1 = z1: P v1 = v1
    Typed_Eq1 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_And1() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y1 And": P y1 And y1: P y1 And i1: P y1 And l1: P y1 And q1: P y1 And s1: P y1 And d1: P y1 And c1: P y1 And t1: P y1 And b1: P y1 And z1: P y1 And v1
    out = out & vbLf & "i1 And": P i1 And y1: P i1 And i1: P i1 And l1: P i1 And q1: P i1 And s1: P i1 And d1: P i1 And c1: P i1 And t1: P i1 And b1: P i1 And z1: P i1 And v1
    out = out & vbLf & "l1 And": P l1 And y1: P l1 And i1: P l1 And l1: P l1 And q1: P l1 And s1: P l1 And d1: P l1 And c1: P l1 And t1: P l1 And b1: P l1 And z1: P l1 And v1
    out = out & vbLf & "q1 And": P q1 And y1: P q1 And i1: P q1 And l1: P q1 And q1: P q1 And s1: P q1 And d1: P q1 And c1: P q1 And t1: P q1 And b1: P q1 And z1: P q1 And v1
    out = out & vbLf & "s1 And": P s1 And y1: P s1 And i1: P s1 And l1: P s1 And q1: P s1 And s1: P s1 And d1: P s1 And c1: P s1 And t1: P s1 And b1: P s1 And z1: P s1 And v1
    out = out & vbLf & "d1 And": P d1 And y1: P d1 And i1: P d1 And l1: P d1 And q1: P d1 And s1: P d1 And d1: P d1 And c1: P d1 And t1: P d1 And b1: P d1 And z1: P d1 And v1
    out = out & vbLf & "c1 And": P c1 And y1: P c1 And i1: P c1 And l1: P c1 And q1: P c1 And s1: P c1 And d1: P c1 And c1: P c1 And t1: P c1 And b1: P c1 And z1: P c1 And v1
    out = out & vbLf & "t1 And": P t1 And y1: P t1 And i1: P t1 And l1: P t1 And q1: P t1 And s1: P t1 And d1: P t1 And c1: P t1 And t1: P t1 And b1: P t1 And z1: P t1 And v1
    out = out & vbLf & "b1 And": P b1 And y1: P b1 And i1: P b1 And l1: P b1 And q1: P b1 And s1: P b1 And d1: P b1 And c1: P b1 And t1: P b1 And b1: P b1 And z1: P b1 And v1
    out = out & vbLf & "z1 And": P z1 And y1: P z1 And i1: P z1 And l1: P z1 And q1: P z1 And s1: P z1 And d1: P z1 And c1: P z1 And t1: P z1 And b1: P z1 And z1: P z1 And v1
    out = out & vbLf & "v1 And": P v1 And y1: P v1 And i1: P v1 And l1: P v1 And q1: P v1 And s1: P v1 And d1: P v1 And c1: P v1 And t1: P v1 And b1: P v1 And z1: P v1 And v1
    Typed_And1 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_And2() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y2 And": P y2 And y2: P y2 And i2: P y2 And l2: P y2 And q2: P y2 And s2: P y2 And d2: P y2 And c2: P y2 And t2: P y2 And b2: P y2 And z2: P y2 And v2
    out = out & vbLf & "i2 And": P i2 And y2: P i2 And i2: P i2 And l2: P i2 And q2: P i2 And s2: P i2 And d2: P i2 And c2: P i2 And t2: P i2 And b2: P i2 And z2: P i2 And v2
    out = out & vbLf & "l2 And": P l2 And y2: P l2 And i2: P l2 And l2: P l2 And q2: P l2 And s2: P l2 And d2: P l2 And c2: P l2 And t2: P l2 And b2: P l2 And z2: P l2 And v2
    out = out & vbLf & "q2 And": P q2 And y2: P q2 And i2: P q2 And l2: P q2 And q2: P q2 And s2: P q2 And d2: P q2 And c2: P q2 And t2: P q2 And b2: P q2 And z2: P q2 And v2
    out = out & vbLf & "s2 And": P s2 And y2: P s2 And i2: P s2 And l2: P s2 And q2: P s2 And s2: P s2 And d2: P s2 And c2: P s2 And t2: P s2 And b2: P s2 And z2: P s2 And v2
    out = out & vbLf & "d2 And": P d2 And y2: P d2 And i2: P d2 And l2: P d2 And q2: P d2 And s2: P d2 And d2: P d2 And c2: P d2 And t2: P d2 And b2: P d2 And z2: P d2 And v2
    out = out & vbLf & "c2 And": P c2 And y2: P c2 And i2: P c2 And l2: P c2 And q2: P c2 And s2: P c2 And d2: P c2 And c2: P c2 And t2: P c2 And b2: P c2 And z2: P c2 And v2
    out = out & vbLf & "t2 And": P t2 And y2: P t2 And i2: P t2 And l2: P t2 And q2: P t2 And s2: P t2 And d2: P t2 And c2: P t2 And t2: P t2 And b2: P t2 And z2: P t2 And v2
    out = out & vbLf & "b2 And": P b2 And y2: P b2 And i2: P b2 And l2: P b2 And q2: P b2 And s2: P b2 And d2: P b2 And c2: P b2 And t2: P b2 And b2: P b2 And z2: P b2 And v2
    out = out & vbLf & "z2 And": P z2 And y2: P z2 And i2: P z2 And l2: P z2 And q2: P z2 And s2: P z2 And d2: P z2 And c2: P z2 And t2: P z2 And b2: P z2 And z2: P z2 And v2
    out = out & vbLf & "v2 And": P v2 And y2: P v2 And i2: P v2 And l2: P v2 And q2: P v2 And s2: P v2 And d2: P v2 And c2: P v2 And t2: P v2 And b2: P v2 And z2: P v2 And v2
    Typed_And2 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_Like1() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "y1 Like": P y1 Like y1: P y1 Like i1: P y1 Like l1: P y1 Like q1: P y1 Like s1: P y1 Like d1: P y1 Like c1: P y1 Like t1: P y1 Like b1: P y1 Like z1: P y1 Like v1
    out = out & vbLf & "i1 Like": P i1 Like y1: P i1 Like i1: P i1 Like l1: P i1 Like q1: P i1 Like s1: P i1 Like d1: P i1 Like c1: P i1 Like t1: P i1 Like b1: P i1 Like z1: P i1 Like v1
    out = out & vbLf & "l1 Like": P l1 Like y1: P l1 Like i1: P l1 Like l1: P l1 Like q1: P l1 Like s1: P l1 Like d1: P l1 Like c1: P l1 Like t1: P l1 Like b1: P l1 Like z1: P l1 Like v1
    out = out & vbLf & "q1 Like": P q1 Like y1: P q1 Like i1: P q1 Like l1: P q1 Like q1: P q1 Like s1: P q1 Like d1: P q1 Like c1: P q1 Like t1: P q1 Like b1: P q1 Like z1: P q1 Like v1
    out = out & vbLf & "s1 Like": P s1 Like y1: P s1 Like i1: P s1 Like l1: P s1 Like q1: P s1 Like s1: P s1 Like d1: P s1 Like c1: P s1 Like t1: P s1 Like b1: P s1 Like z1: P s1 Like v1
    out = out & vbLf & "d1 Like": P d1 Like y1: P d1 Like i1: P d1 Like l1: P d1 Like q1: P d1 Like s1: P d1 Like d1: P d1 Like c1: P d1 Like t1: P d1 Like b1: P d1 Like z1: P d1 Like v1
    out = out & vbLf & "c1 Like": P c1 Like y1: P c1 Like i1: P c1 Like l1: P c1 Like q1: P c1 Like s1: P c1 Like d1: P c1 Like c1: P c1 Like t1: P c1 Like b1: P c1 Like z1: P c1 Like v1
    out = out & vbLf & "t1 Like": P t1 Like y1: P t1 Like i1: P t1 Like l1: P t1 Like q1: P t1 Like s1: P t1 Like d1: P t1 Like c1: P t1 Like t1: P t1 Like b1: P t1 Like z1: P t1 Like v1
    out = out & vbLf & "b1 Like": P b1 Like y1: P b1 Like i1: P b1 Like l1: P b1 Like q1: P b1 Like s1: P b1 Like d1: P b1 Like c1: P b1 Like t1: P b1 Like b1: P b1 Like z1: P b1 Like v1
    out = out & vbLf & "z1 Like": P z1 Like y1: P z1 Like i1: P z1 Like l1: P z1 Like q1: P z1 Like s1: P z1 Like d1: P z1 Like c1: P z1 Like t1: P z1 Like b1: P z1 Like z1: P z1 Like v1
    out = out & vbLf & "v1 Like": P v1 Like y1: P v1 Like i1: P v1 Like l1: P v1 Like q1: P v1 Like s1: P v1 Like d1: P v1 Like c1: P v1 Like t1: P v1 Like b1: P v1 Like z1: P v1 Like v1
    Typed_Like1 = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

Public Function Typed_Unary() As String
    Fill
    On Error GoTo Bad
    out = out & vbLf & "neg": P -y1: P -i1: P -l1: P -q1: P -s1: P -d1: P -c1: P -t1: P -b1: P -z1: P -v1
    out = out & vbLf & "Not": P Not y1: P Not i1: P Not l1: P Not q1: P Not s1: P Not d1: P Not c1: P Not t1: P Not b1: P Not z1: P Not v1
    out = out & vbLf & "neg": P -y2: P -i2: P -l2: P -q2: P -s2: P -d2: P -c2: P -t2: P -b2: P -z2: P -v2
    out = out & vbLf & "Not": P Not y2: P Not i2: P Not l2: P Not q2: P Not s2: P Not d2: P Not c2: P Not t2: P Not b2: P Not z2: P Not v2
    Typed_Unary = Mid$(out, 2)
    Exit Function
Bad:
    E
    Resume Next
End Function

