' What the questions share: every file that does not have Show itself gets this module beside its own.
' Short names of types: Y Byte, I Integer, L Long, LL LongLong, S Single, D Double, C Currency, N Decimal, T Date, B Boolean, $ String.
Option Explicit

Private Type Eight
    v As Double
End Type
Private Type TwoLongs
    lo As Long
    hi As Long
End Type

Private out As String

' The bits of a Double in hexadecimal.
Public Function Bits(ByVal d As Double) As String
    Dim e As Eight, t As TwoLongs
    e.v = d
    LSet t = e
    Bits = Right$("0000000" & Hex$(t.hi), 8) & Right$("0000000" & Hex$(t.lo), 8)
End Function

' A value with its type; a number whose text does not read back as itself with its bits.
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
        Case vbDouble: Show = "D" & CStr(v) & Unlike(CDbl(v))
        Case vbDate: Show = "T" & CStr(CDbl(v)) & Unlike(CDbl(v))
        Case Else: Show = "?" & VarType(v)
    End Select
End Function

Private Function Unlike(ByVal d As Double) As String
    On Error Resume Next
    If Bits(CDbl(CStr(d))) <> Bits(d) Then Unlike = "=" & Bits(d)
    If Err.Number <> 0 Then Unlike = "=" & Bits(d)
End Function

' Notes a value, or the error there is.
Public Sub P(v As Variant)
    Dim n As Long
    n = Err.Number
    If n <> 0 Then out = out & "E" & n & vbLf Else out = out & Show(v) & vbLf
    Err.Clear
End Sub

' What was noted since the last time.
Public Function Done() As String
    Done = out
    out = ""
End Function
