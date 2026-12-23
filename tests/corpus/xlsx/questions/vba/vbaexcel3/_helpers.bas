' What the questions about shapes, charts, pivot tables and queries share: every file of this folder gets this module beside its own.
' A value is noted with its type: Y Byte, I Integer, L Long, LL LongLong, S Single, D Double, C Currency, N Decimal, T Date, B Boolean, $ String, err an
' error value; a range as its address without dollars, an array element by element.
Option Explicit

Private out As String

' Notes a value. "P x: Er" notes an error in its place where finding the value failed: P is not called then.
Public Sub P(v As Variant)
    Note
    out = out & Show(v) & vbLf
End Sub

' Notes several values in one line.
Public Sub Ps(ParamArray v() As Variant)
    Dim i As Long, s As String
    Note
    For i = LBound(v) To UBound(v)
        If i > LBound(v) Then s = s & " | "
        s = s & Show(v(i))
    Next
    out = out & s & vbLf
End Sub

' Notes a text as it is.
Public Sub T(s As String)
    Note
    out = out & s & vbLf
End Sub

' Notes the error that kept P from being called: E and its number.
Public Sub Er()
    If Err.Number <> 0 Then out = out & "E" & Err.Number & vbLf
    Err.Clear
End Sub

' Notes the error of a statement that gives nothing: ! and its number.
Public Sub Note()
    If Err.Number <> 0 Then out = out & "!" & Err.Number & vbLf
    Err.Clear
End Sub

' What was noted since the last time.
Public Function Done() As String
    Note
    Done = out
    out = ""
End Function

' A property of an object by its name, with the error where there is none: "Left S10", "Fill E1004".
Public Sub Q(o As Object, ParamArray names() As Variant)
    Dim i As Long, s As String, v As Variant, n As Long
    Note
    For i = LBound(names) To UBound(names)
        n = 0
        v = Empty
        On Error Resume Next
        v = CallByName(o, names(i), VbGet)
        n = Err.Number
        Err.Clear
        On Error GoTo 0
        If i > LBound(names) Then s = s & ", "
        If n <> 0 Then s = s & names(i) & " E" & n Else s = s & names(i) & " " & Show(v)
    Next
    out = out & s & vbLf
End Sub

' A value with its type. Numbers with a fraction are rounded: Single to 4 places, Double to 6.
Public Function Show(v As Variant) As String
    Dim i As Long, s As String
    If IsObject(v) Then
        If v Is Nothing Then
            Show = "Nothing"
        ElseIf TypeName(v) = "Range" Then
            Show = v.Address(False, False)
        Else
            Show = TypeName(v)
        End If
        Exit Function
    End If
    If IsArray(v) Then
        s = "["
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
        Case vbSingle: Show = "S" & CStr(Round(v, 4))
        Case vbDouble: Show = "D" & CStr(Round(v, 6))
        Case vbDate: Show = "T" & CStr(CDbl(v))
        Case Else: Show = "?" & VarType(v)
    End Select
End Function

' A new, empty sheet "Data" in place of the one before, active.
Public Function Fresh() As Worksheet
    Dim old As Object
    Application.DisplayAlerts = False
    Set Fresh = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    For Each old In ThisWorkbook.Sheets
        If Not old Is Fresh Then
            If old.Name <> "Sheet1" Then old.Delete
        End If
    Next
    Fresh.Name = "Data"
    Fresh.StandardWidth = 10.71
    Fresh.Activate
End Function
