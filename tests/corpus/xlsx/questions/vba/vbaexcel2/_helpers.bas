' What the questions about ranges and what lies on cells share: every file of this folder gets this module beside its own.
' A value is noted with its type: Y Byte, I Integer, L Long, LL LongLong, S Single, D Double, C Currency, N Decimal, T Date, B Boolean, $ String, err an
' error value; a range as its address without dollars, an array row by row.
Option Explicit

Private Type Eight
    v As Double
End Type
Private Type TwoLongs
    lo As Long
    hi As Long
End Type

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

' A new, empty sheet "Data" in place of the one before, active, everything calculated at once. Its columns are as wide as those of a new sheet in the Excel
' that was asked, a German one.
Public Function Fresh() As Worksheet
    Dim old As Object
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationAutomatic
    Application.CutCopyMode = False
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

' The address of a range without dollars, "-" for Nothing.
Public Function At(r As Variant) As String
    If r Is Nothing Then At = "-" Else At = r.Address(False, False)
End Function

' What the cells of a range hold, row by row.
Public Function Held(r As Range) As String
    Dim i As Long, j As Long, s As String
    For i = 1 To r.Rows.Count
        If i > 1 Then s = s & "|"
        For j = 1 To r.Columns.Count
            If j > 1 Then s = s & ";"
            If r.Cells(i, j).HasFormula Then s = s & r.Cells(i, j).Formula Else s = s & Show(r.Cells(i, j).Value)
        Next
    Next
    Held = s
End Function

Private Function Bits(ByVal d As Double) As String
    Dim e As Eight, t As TwoLongs
    e.v = d
    LSet t = e
    Bits = Right$("0000000" & Hex$(t.hi), 8) & Right$("0000000" & Hex$(t.lo), 8)
End Function

Public Function Show(v As Variant) As String
    Dim i As Long, j As Long, s As String, last As Long
    If IsObject(v) Then
        If v Is Nothing Then
            Show = "Nothing"
        ElseIf TypeName(v) = "Range" Then
            Show = "Range " & v.Address(False, False)
        Else
            Show = TypeName(v)
        End If
        Exit Function
    End If
    If IsArray(v) Then
        last = LBound(v, 1) - 1
        On Error Resume Next
        last = UBound(v, 2)
        If Err.Number <> 0 Then
            Err.Clear
            s = TypeName(v) & LBound(v) & "["
            For i = LBound(v) To UBound(v)
                If i > LBound(v) Then s = s & ";"
                s = s & Show(v(i))
            Next
        Else
            s = TypeName(v) & LBound(v, 1) & "," & LBound(v, 2) & "["
            For i = LBound(v, 1) To UBound(v, 1)
                If i > LBound(v, 1) Then s = s & "|"
                For j = LBound(v, 2) To last
                    If j > LBound(v, 2) Then s = s & ";"
                    s = s & Show(v(i, j))
                Next
            Next
        End If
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
        Case vbSingle: Show = "S" & CStr(v)
        Case vbDouble: Show = "D" & CStr(v) & Unlike(CDbl(v))
        Case vbDate: Show = "T" & CStr(CDbl(v)) & Unlike(CDbl(v))
        Case Else: Show = "?" & VarType(v)
    End Select
End Function

Private Function Unlike(ByVal d As Double) As String
    On Error Resume Next
    If Bits(CDbl(CStr(d))) <> Bits(d) Then Unlike = "=" & Bits(d)
    If Err.Number <> 0 Then Unlike = "=" & Bits(d)
    Err.Clear
End Function
