' What cells give and what becomes of values given to them: Value, Value2, Text, arrays.
'== Questions
Option Explicit

' What a cell makes of a value: its value, Value2, the format it has afterwards and the text it shows.
Private Function Taken(c As Range) As String
    Taken = Show(c.Value) & " | " & Show(c.Value2) & " | " & c.NumberFormat & " | " & c.Text & " | " & c.Formula & " | " & c.PrefixCharacter
End Function

Private Function Given(v As Variant) As String
    If IsObject(v) Then Given = TypeName(v) Else Given = Show(v)
End Function

Private Sub T(ws As Worksheet, v As Variant)
    Dim c As Range
    Note
    Set c = ws.Range("A1")
    c.Clear
    On Error Resume Next
    c.Value = v
    Note
    P Given(v) & " > " & Taken(c): Er
End Sub

Private Sub T2(ws As Worksheet, v As Variant)
    Dim c As Range
    Note
    Set c = ws.Range("A1")
    c.Clear
    On Error Resume Next
    c.Value2 = v
    Note
    P Given(v) & " > " & Taken(c): Er
End Sub

' The same with a format the cell had before.
Private Sub F(ws As Worksheet, ByVal format As String, v As Variant)
    Dim c As Range
    Note
    Set c = ws.Range("A1")
    c.Clear
    c.NumberFormat = format
    On Error Resume Next
    c.Value = v
    Note
    P format & " " & Given(v) & " > " & Taken(c): Er
End Sub

Public Function Given_Types() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    T ws, 5: Er
    T ws, 5&: Er
    T ws, 5!: Er
    T ws, 5.25: Er
    T ws, 5@: Er
    T ws, 5.123456@: Er
    T ws, -5.5@: Er
    T ws, CDec("5.5"): Er
    T ws, CDec("12345678901234567890"): Er
    T ws, CByte(5): Er
    T ws, 5^: Er
    T ws, 9007199254740993^: Er
    T ws, 0.1!: Er
    T ws, 1E+300: Er
    T ws, 1.7976931348623157E+308: Er
    T ws, 1E-310: Er
    T ws, -0#: Er
    T ws, True: Er
    T ws, False: Er
    T ws, #1/2/2003#: Er
    T ws, #1/2/2003 4:05:06 AM#: Er
    T ws, #4:05:06 AM#: Er
    T ws, CDate(0): Er
    T ws, CDate(-1): Er
    T ws, CDate(1.5): Er
    T ws, CDate(60): Er
    T ws, #1/1/1900#: Er
    T ws, #3/1/1900#: Er
    T ws, #12/31/9999#: Er
    T ws, "text": Er
    T ws, "": Er
    T ws, vbNullString: Er
    T ws, Empty: Er
    T ws, Null: Er
    T ws, CVErr(xlErrNA): Er
    T ws, CVErr(xlErrDiv0): Er
    T ws, CVErr(xlErrName): Er
    T ws, CVErr(xlErrNull): Er
    T ws, CVErr(xlErrNum): Er
    T ws, CVErr(xlErrRef): Er
    T ws, CVErr(xlErrValue): Er
    T ws, CVErr(2043): Er
    T ws, CVErr(2045): Er
    T ws, CVErr(5): Er
    T ws, Nothing: Er
    T ws, Array(): Er
    T ws, Array(7, 8): Er
    ws.Range("C1").Value = 77
    T ws, ws.Range("C1"): Er
    T ws, ws.Range("C1:D2"): Er
    T ws, ws: Er
    Given_Types = Done()
End Function

Public Function Given_Types_Value2() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    T2 ws, 5: Er
    T2 ws, 5@: Er
    T2 ws, 5.123456@: Er
    T2 ws, CDec("5.5"): Er
    T2 ws, True: Er
    T2 ws, #1/2/2003#: Er
    T2 ws, #1/2/2003 4:05:06 AM#: Er
    T2 ws, #4:05:06 AM#: Er
    T2 ws, "text": Er
    T2 ws, "5": Er
    T2 ws, "1/2/2003": Er
    T2 ws, "5 %": Er
    T2 ws, "5%": Er
    T2 ws, Empty: Er
    T2 ws, Null: Er
    T2 ws, CVErr(xlErrNA): Er
    T2 ws, "=1+2": Er
    Given_Types_Value2 = Done()
End Function

' Texts are taken as if typed, in the notation of the United States.
Public Function Given_Texts() As String
    Dim ws As Worksheet, v As Variant, e As String
    On Error Resume Next
    Set ws = Fresh: e = ChrW(8364)
    For Each v In Array("5", " 5", "5 ", "+5", "-5", "5-", "(5)", "5.25", "5,25", "1,234", "1,234.5", "1.234,5", "12,34", "1,2345", "1 234", ".5", "5.", "1e3", "1E+3", "1e", "1e400", _
        "5%", "5.5%", "%5", "$5", "$1,234.50", "-$5", "($5)", "5$", e & "5", "5 " & e, "5,00 " & e, "5.00" & e, "EUR 5", "£5", _
        "1/2", "0 1/2", "1 1/2", "3 3/8", "1/2/2003", "13/2/2003", "2/13/2003", "1-2-2003", "1.2.2003", "01.02.2003", "2003-01-02", "2003/1/2", "1/2/03", "1/2/30", "1/2/29", _
        "Jan 2, 2003", "January 2, 2003", "2 Jan 2003", "2-Jan-2003", "Jan-03", "Jan 2003", "2-Jan", "Jan", "1. Januar 2003", "2. Mai 2003", "May 2, 2003", "Dez 2003", "Dec 2003", _
        "4:05", "4:05:06", "4:05 PM", "4:05 pm", "16:05", "25:00", "4:05:06.7", "1/2/2003 4:05", "1/2/2003 4:05 PM", "24:00", "4 PM", "4PM", "04:60", _
        "TRUE", "true", "True", "FALSE", "WAHR", "wahr", "Falsch", "#N/A", "#NV", "#DIV/0!", "#VALUE!", "#WERT!", "#REF!", "#NAME?", "#NULL!", "#NUM!", "#n/a", "#SPILL!", "#foo", _
        "'5", "'", "''5", "'=1+2", "'text", "=1+2", "=SUM(1,2)", "=SUMME(1;2)", "=", "==1", "=foo", "= 1 + 2", " =1+2", "+1+2", "-1+2", "+A2", "@SUM(1,2)", "=1+", "=""a""&""b""", _
        "a" & vbLf & "b", "a" & vbCr & "b", "a" & vbCrLf & "b", "a" & vbTab & "b", vbLf, " ", "  ", "1" & vbLf, "007", "+49 30", "12:34:56 h", "1E5", "1D5", "1_000", "&H10", "1/0", "0/5", "32/1", "2/30", "2/29/2003", "2/29/1900", "1/1/1899", "12/31/9999", "1/1/10000")
        T ws, v: Er
    Next
    Given_Texts = Done()
End Function

' The same where the cell has a format already.
Public Function Given_To_Formats() As String
    Dim ws As Worksheet, i As Variant
    On Error Resume Next
    Set ws = Fresh
    For Each i In Array("@", "0.00", "General", "m/d/yyyy", "0%", "$#,##0.00", "h:mm", "# ?/?", "0.00E+00", "#,##0", """x""0", "dd.mm.yyyy hh:mm")
        F ws, i, 5: Er
        F ws, i, 0.5: Er
        F ws, i, "5": Er
        F ws, i, "0.5": Er
        F ws, i, "5%": Er
        F ws, i, "$5": Er
        F ws, i, "1/2/2003": Er
        F ws, i, "4:05": Er
        F ws, i, "1 1/2": Er
        F ws, i, "1e3": Er
        F ws, i, "1,234": Er
        F ws, i, "TRUE": Er
        F ws, i, "text": Er
        F ws, i, "=1+2": Er
        F ws, i, "'5": Er
        F ws, i, 5@: Er
        F ws, i, #1/2/2003#: Er
        F ws, i, #1/2/2003 4:05:06 AM#: Er
        F ws, i, #4:05:06 AM#: Er
        F ws, i, True: Er
        F ws, i, Empty: Er
        F ws, i, "": Er
        F ws, i, CVErr(xlErrNA): Er
    Next
    Given_To_Formats = Done()
End Function

' What Value and Value2 give of a cell, by its format.
Public Function Read_By_Format() As String
    Dim ws As Worksheet, i As Variant, c As Range, e As String
    On Error Resume Next
    Set ws = Fresh: e = ChrW(8364)
    Set c = ws.Range("B2")
    For Each i In Array("General", "0", "0.00", "@", "m/d/yyyy", "h:mm", "[h]:mm", "mm:ss", "d", "yyyy", "mmm", "m/d/yyyy h:mm", "$#,##0.00", "#,##0.00 $", "$0", "#,##0 [$" & e & "-407]", "#,##0.00 " & e, "[$" & e & "-2] #,##0.00", "[$EUR] 0.00", "[$USD] #,##0", """$""0", "\$0", "_($* #,##0.00_)", "0%", "0.00E+00", "# ?/?", "[Red]0", """date""0", "0;m/d/yyyy", "m/d/yyyy;0", "0 [$x]", "[$-407]0", "[$-409]d", "s.00", "general", "#,##0.00 """ & e & """", "#,##0.00\ ""kr""", "£0", "¥0")
        c.NumberFormat = i
        Note
        c.Value2 = 12345.6789012
        P i & " | " & Show(c.Value) & " | " & Show(c.Value2) & " | " & c.Text: Er
    Next
    c.NumberFormat = "$0.00"
    c.Value2 = 1E+16
    P c.Value: Er
    c.Value2 = 922337203685477#
    P c.Value: Er
    c.Value2 = 922337203685478#
    P c.Value: Er
    c.Value2 = 0.00005
    P c.Value: Er
    c.Value2 = 0.00015
    P c.Value: Er
    c.Value2 = -0.00015
    P c.Value: Er
    c.NumberFormat = "m/d/yyyy"
    c.Value2 = -1
    P c.Value: Er
    P c.Text: Er
    c.Value2 = 2958465.9
    P c.Value: Er
    c.Value2 = 2958466
    P c.Value: Er
    c.Value2 = 0
    P c.Value: Er
    c.Value2 = 59
    P c.Value: Er
    c.Value2 = 60
    P c.Value: Er
    c.Value2 = 61
    P c.Value: Er
    c.Value2 = 1E+300
    P c.Value: Er
    c.Value2 = True
    P c.Value: Er
    c.Value2 = "x"
    P c.Value: Er
    c.Formula = "=1/0"
    P c.Value: Er
    P c.Value2: Er
    P c.Text: Er
    c.Formula = "=A1"
    P c.Value: Er
    c.ClearContents
    P c.Value: Er
    P c.Value2: Er
    Read_By_Format = Done()
End Function

Public Function Read_Many() As String
    Dim ws As Worksheet, v As Variant, r As Range
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = 1: ws.Range("B1").Value = "x": ws.Range("A2").Value = #1/2/2003#: ws.Range("B2").Value = 5@: ws.Range("C2").Formula = "=NA()": ws.Range("C1").Value = True
    P ws.Range("A1:C3").Value: Er
    P ws.Range("A1:C3").Value2: Er
    P ws.Range("A1:C3"): Er
    P ws.Range("A1:C1").Value: Er
    P ws.Range("A1:A3").Value: Er
    P ws.Range("A1").Value: Er
    P ws.Range("D4:E5").Value: Er
    P ws.Range("A1:B1,A2").Value: Er
    P ws.Range("C1,A2").Value: Er
    P ws.Range("A1:B2").Rows(2).Value: Er
    P ws.Range("A1:C3").Columns(2).Value: Er
    P ws.Range("A1:C3").Value(): Er
    P ws.Range("A1:C3").Value(xlRangeValueDefault): Er
    P ws.Range("A1").Value(5): Er
    P Len(ws.Range("A1").Value(xlRangeValueXMLSpreadsheet)) > 100: Er
    P Left$(ws.Range("A1").Value(xlRangeValueXMLSpreadsheet), 21): Er
    P Left$(ws.Range("A1").Value(xlRangeValueMSPersistXML), 20): Er
    v = ws.Range("A1:B2")
    P v: Er
    v = ws.Range("A1:B2").Value
    P UBound(v, 1) & " " & UBound(v, 2) & " " & LBound(v, 1): Er
    P IsArray(ws.Range("A1").Value): Er
    P IsArray(ws.Range("A1:A2").Value): Er
    P VarType(ws.Range("A1:B2").Value): Er
    P VarType(ws.Range("A1:B2")): Er
    P ws.Range("A1:B2").Text: Er
    P ws.Range("D4:E5").Text: Er
    P ws.Range("A1").Text: Er
    ws.Range("E1:E3").Value = "a"
    P ws.Range("E1:E3").Text: Er
    ws.Range("E1:E3").Value = 5: ws.Range("E2").NumberFormat = "0.0"
    P ws.Range("E1:E3").Text: Er
    P ws.Range("E1,E3").Text: Er
    P ws.Range("E1:E3").Formula: Er
    P ws.Columns("A").Value(1, 1): Er
    P UBound(ws.Range("A1:A1048576").Value, 1): Er
    Read_Many = Done()
End Function

Public Function Write_Many() As String
    Dim ws As Worksheet, v As Variant, a(1 To 2, 1 To 3) As Variant, d(0 To 2) As Double, s(1 To 3) As String, n(1 To 2, 1 To 2) As Long, i As Long, j As Long
    Dim three(1 To 2, 1 To 2, 1 To 2) As Variant, w(1 To 2) As Variant
    On Error Resume Next
    Set ws = Fresh
    For i = 1 To 2: For j = 1 To 3: a(i, j) = i * 10 + j: Next: Next
    ws.Range("A1:C2").Value = a: P Held(ws.Range("A1:D3")): Er: ws.Cells.Clear
    ws.Range("A1:D3").Value = a: P Held(ws.Range("A1:E4")): Er: ws.Cells.Clear
    ws.Range("A1:B1").Value = a: P Held(ws.Range("A1:D3")): Er: ws.Cells.Clear
    ws.Range("A1").Value = a: P Held(ws.Range("A1:D3")): Er: ws.Cells.Clear
    ws.Range("A1").Resize(2, 3).Value = a: P Held(ws.Range("A1:D3")): Er: ws.Cells.Clear
    For i = 0 To 2: d(i) = i + 0.5: s(i + 1) = "s" & i: Next
    ws.Range("A1:C1").Value = d: P Held(ws.Range("A1:D2")): Er: ws.Cells.Clear
    ws.Range("A1:A3").Value = d: P Held(ws.Range("A1:B3")): Er: ws.Cells.Clear
    ws.Range("A1:C2").Value = d: P Held(ws.Range("A1:D3")): Er: ws.Cells.Clear
    ws.Range("A1:D1").Value = d: P Held(ws.Range("A1:D1")): Er: ws.Cells.Clear
    ws.Range("A1:C1").Value = s: P Held(ws.Range("A1:D2")): Er: ws.Cells.Clear
    ws.Range("A1:C1").Value = Array("1/2/2003", "5%", "=1+1"): P Held(ws.Range("A1:D1")): Er: P ws.Range("A1").NumberFormat & " " & ws.Range("B1").NumberFormat: Er: ws.Cells.Clear
    ws.Range("A1:C1").Value2 = Array(#1/2/2003#, 5@, "x"): P Held(ws.Range("A1:D1")): Er: P ws.Range("A1").NumberFormat & " " & ws.Range("B1").NumberFormat: Er: ws.Cells.Clear
    ws.Range("A1:C1").Value = Array(#1/2/2003#, 5@, Empty): P Held(ws.Range("A1:D1")): Er: P ws.Range("A1").NumberFormat & " " & ws.Range("B1").NumberFormat: Er: ws.Cells.Clear
    ws.Range("A1:C1").Value = Array(1, Null, 3): P Held(ws.Range("A1:D1")): Er: ws.Cells.Clear
    ws.Range("A1:C1").Value = Array(1, CVErr(xlErrNA), 3): P Held(ws.Range("A1:D1")): Er: ws.Cells.Clear
    ws.Range("A1:B2").Value = Array(Array(1, 2), Array(3, 4)): P Held(ws.Range("A1:C3")): Er: ws.Cells.Clear
    w(1) = Array(1, 2): w(2) = Array(3, 4)
    ws.Range("A1:B2").Value = w: P Held(ws.Range("A1:C3")): Er: ws.Cells.Clear
    ws.Range("A1:A3").Value = Application.Transpose(d): P Held(ws.Range("A1:B3")): Er: ws.Cells.Clear
    ws.Range("A1:B2").Value = three: P Held(ws.Range("A1:C3")): Er: ws.Cells.Clear
    ws.Range("A1:B2").Value = n: P Held(ws.Range("A1:C3")): Er: ws.Cells.Clear
    ws.Range("A1:B2,D1:E2").Value = a: P Held(ws.Range("A1:F3")): Er: ws.Cells.Clear
    ws.Range("A1:B2").Value = 7: P Held(ws.Range("A1:C3")): Er: ws.Cells.Clear
    ws.Range("A1:B2,D4").Value = "x": P Held(ws.Range("A1:D4")): Er: ws.Cells.Clear
    ws.Range("A1:B2").Value = Empty: P Held(ws.Range("A1:C3")): Er: ws.Cells.Clear
    ws.Range("A1:B2").Value = a: ws.Range("D1:E2").Value = ws.Range("A1:B2").Value: P Held(ws.Range("D1:E2")): Er: ws.Cells.Clear
    ws.Range("A1:B2").Value = a: ws.Range("D1:E2").Value = ws.Range("A1:B2"): P Held(ws.Range("D1:E2")): Er: ws.Cells.Clear
    ws.Range("A1:B2").Value = a: ws.Range("D1") = ws.Range("A1:B2"): P Held(ws.Range("D1:E2")): Er: ws.Cells.Clear
    ws.Range("A1") = 5: ws.Range("B1") = ws.Range("A1"): P Held(ws.Range("A1:B1")): Er: ws.Cells.Clear
    ws.Range("A1:B2") = [{1,2;3,4}]: P Held(ws.Range("A1:B2")): Er: ws.Cells.Clear
    ws.Cells(1, 1) = "a": ws.Cells(1, 2) = "b": P Held(ws.Range("A1:B1")): Er: ws.Cells.Clear
    [A1] = 3: [B1:C1] = 4: P Held(ws.Range("A1:C1")): Er: ws.Cells.Clear
    ws.Range("A1").Item(2, 2) = 9: P Held(ws.Range("A1:B2")): Er: ws.Cells.Clear
    ws.Range("A1:B2")(3) = 9: P Held(ws.Range("A1:B2")): Er: ws.Cells.Clear
    Write_Many = Done()
End Function

' Long texts, numbers with many digits, and what a cell refuses.
Public Function Limits() As String
    Dim ws As Worksheet, c As Range
    On Error Resume Next
    Set ws = Fresh: Set c = ws.Range("A1")
    c.Value = String$(32767, "a"): P Len(c.Value): Er: P Len(c.Text): Er
    c.Value = String$(32768, "b"): P Len(c.Value): Er: P Left$(c.Value, 1): Er
    c.Value = String$(40000, "c"): P Len(c.Value): Er: P Left$(c.Value, 1): Er
    c.Value = String$(8221, "d"): P Len(c.Text): Er
    c.Value = String$(1025, "e"): P Len(c.Text): Er
    c.Formula = "=REPT(""x"",2000)": P Len(c.Text): Er
    c.Clear
    c.Value = "12345678901234567890": P Taken(c): Er
    c.Value = 12345678901234567890#: P Taken(c): Er
    c.Value = "123456789012345678": P Taken(c): Er
    c.Value = 0.1 + 0.2: P Taken(c): Er
    c.Value = "0.30000000000000004": P Taken(c): Er
    c.Clear
    c.Value = 1234567890123#: P c.Text: Er
    c.Value = 123456789012#: P c.Text: Er
    c.Value = 0.000012345: P c.Text: Er
    c.Value = 1 / 3: P c.Text: Er
    P c.ColumnWidth: Er
    ws.Range("A1:B2").Merge
    ws.Range("A1").Value = 5
    ws.Range("B2").Value = 6
    P Held(ws.Range("A1:B2")): Er
    ws.Range("A1:B2").Value = 7
    P Held(ws.Range("A1:B2")): Er
    P ws.Range("A1:B2").Value: Er
    P ws.Range("B2").Value: Er
    P ws.Range("B2").Text: Er
    ws.Range("D1:D3").FormulaArray = "=ROW(1:3)"
    ws.Range("D2").Value = 5
    P Held(ws.Range("D1:D3")): Er
    ws.Range("D1:D3").Value = 5
    P Held(ws.Range("D1:D3")): Er
    ws.Protect
    ws.Range("F1").Value = 5
    P ws.Range("F1").Value: Er
    ws.Unprotect
    ws.Range("F1").Value = 5
    P ws.Range("F1").Value: Er
    Limits = Done()
End Function

' Arithmetic and comparisons with cells.
Public Function In_Expressions() As String
    Dim ws As Worksheet, i As Long
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = 5: ws.Range("A2").Value = "7": ws.Range("A3").Value = "text": ws.Range("A4").Value = #1/2/2003#: ws.Range("A5").Value = True: ws.Range("A6").Formula = "=1/0": ws.Range("A7").Value = 2.5@
    P ws.Range("A1") + 1: Er
    P ws.Range("A1") & ws.Range("A2"): Er
    P ws.Range("A1") + ws.Range("A2"): Er
    P ws.Range("A1") * 2.5: Er
    P ws.Range("A1") = 5: Er
    P ws.Range("A1") = "5": Er
    P ws.Range("A2") = 7: Er
    P ws.Range("A3") = "text": Er
    P ws.Range("A3") = "TEXT": Er
    P ws.Range("A3") + 1: Er
    P ws.Range("A4") + 1: Er
    P ws.Range("A5") + 1: Er
    P ws.Range("A6") + 1: Er
    P ws.Range("A6") = 1: Er
    P IsError(ws.Range("A6")): Er
    P IsError(ws.Range("A6").Value): Er
    P IsEmpty(ws.Range("B1")): Er
    P IsEmpty(ws.Range("B1").Value): Er
    P IsEmpty(ws.Range("A1:A2")): Er
    P IsNumeric(ws.Range("A1")): Er
    P IsNumeric(ws.Range("A2")): Er
    P IsNumeric(ws.Range("A3")): Er
    P IsNumeric(ws.Range("B1")): Er
    P IsDate(ws.Range("A4")): Er
    P IsDate(ws.Range("A1")): Er
    P ws.Range("B1") = 0: Er
    P ws.Range("B1") = "": Er
    P Len(ws.Range("A1")): Er
    P Len(ws.Range("A3")): Er
    P Len(ws.Range("B1")): Er
    P CStr(ws.Range("A4")): Er
    P CStr(ws.Range("A6")): Er
    P CLng(ws.Range("A7")): Er
    P TypeName(ws.Range("A7").Value): Er
    P TypeName(ws.Range("A7").Value2): Er
    P ws.Range("A1:A2") = 5: Er
    P Not ws.Range("A5"): Er
    P -ws.Range("A1"): Er
    P UCase(ws.Range("A3")): Er
    P ws.Range("A3") Like "te*": Er
    i = ws.Range("A1"): P i: Er
    i = ws.Range("A3"): P i: Er
    i = ws.Range("A1").Value + ws.Range("A7").Value: P i: Er
    If ws.Range("A5") Then P "yes": Er
    If ws.Range("A1") Then P "yes": Er
    If ws.Range("B1") Then P "yes" Else P "no"
    Select Case ws.Range("A1")
        Case 1 To 4: P "low": Er
        Case 5: P "five": Er
    End Select
    P Month(ws.Range("A4")): Er
    P Format(ws.Range("A4"), "yyyy-mm-dd"): Er
    P Val(ws.Range("A2")): Er
    P Application.WorksheetFunction.Sum(ws.Range("A1:A2")): Er
    In_Expressions = Done()
End Function
