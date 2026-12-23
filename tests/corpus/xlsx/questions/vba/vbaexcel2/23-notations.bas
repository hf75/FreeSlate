' Which notation texts are in: number formats with the user's currency sign, what Find and Replace look at and enter, blank cells replaced; and what
' the allowances of a protected sheet let a macro do.
Option Explicit

Private Sub F(r As Range, code As String)
    On Error Resume Next
    r.NumberFormat = "General": r.NumberFormat = code
    If Err.Number <> 0 Then
        P Replace(code, ChrW(8364), "EUR") & " > " & Err.Number: Er: Err.Clear
    Else
        P Replace(code & " > " & r.NumberFormat & " | " & r.NumberFormatLocal & " | " & r.Text & " | " & TypeName(r.Value), ChrW(8364), "EUR"): Er
    End If
End Sub

Public Function Codes() As String
    Dim ws As Worksheet, r As Range, v As Variant, e As String
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("A1"): r.Value = 1234.567: e = ChrW(8364): ws.Columns(1).ColumnWidth = 30
    For Each v In Array("#,##0.00 ""E""", "#,##0.00 \E", "#,##0.00 E", "E#,##0.00", """E""#,##0.00", "[$E-407] #,##0.00", "[$E] #,##0.00", "#,##0.00 [$E-1]", "[$$-409]#,##0.00", """$""#,##0.00", "\$#,##0.00", "0 $", "0.00 $;-0.00 $", "0;$0", "_($* #,##0.00_)", "$ #,##0", "0 ""$ x""", "[$$] 0", "[$USD] 0")
        F r, Replace(CStr(v), "E", e): Er
    Next
    For Each v In Array("r", "rr", "W", "ah", "hr", "wr", "wah", "aa", "aaa", "aaaa", "j", "t", "T", "k", "z", "TT", "0.TT", "T.M", "MM.J", ".MM", "MM.", "n", "N", "u", "b", "bb", "g", "gg", "ee", "E", "Std", "St.", "0 St", "0 Std", "0 r", "0 x", "0 E", "0 m", "0 d", "d r", "0 ""r""")
        F r, CStr(v): Er
    Next
    For Each v In Array("0,00", "0,0", "#,#", "0,000", "00,000", "#,##", "0,0.0", "#,##0,0", ",0", "0,", "0,,", "0.0,", "#,###", "# ##0", "##,##0.00", "#,0", "0,#", "0 0", "000,0", "#,##0.0,0", "#,##0;#,0", "0.0,0", "?,??0", "0,0%", "#,#0 x", "0/00", "0,0/0")
        F r, CStr(v): Er
    Next
    For Each v In Array("dd.mm", "mm.yy", "d.m.yyyy h:mm", "dd.mm.yyyy hh:mm", "hh:mm:ss", "[hh]:mm", "h:mm AM/PM", "d-m-yyyy", "yyyy.mm.dd", "d. mmm", "dd,mm", "h.mm", "mm:ss.0", "mm:ss,0", "ss.00", "yyyy-mm-dd hh:mm:ss.000", "d/m/yyyy", "dd/mm/yyyy;@", "m/d/yyyy;@", "[$-407]d. mmm. yyyy", "[$-409]d. mmm. yyyy", "mmm yy", "mmm-yy", "ddd", "dddd", "ddd dd.mm.", "h ""Uhr""", "h \U\h\r", "hh:mm:ss;@", "h:mm:ss", "hh:mm", "[mm]:ss", "d.m", "q", "ww")
        F r, CStr(v): Er
    Next
    Codes = Done()
End Function

Private Sub R1(ws As Worksheet, what As Variant, by As Variant, Optional whole As Long = 2)
    On Error Resume Next
    ws.Range("A1").Value = 0.5: ws.Range("A2").Formula = "=SUM(B1,0.5)": ws.Range("A3").Value = DateSerial(2003, 1, 2): ws.Range("A4").Value = True: ws.Range("A5").Value = "0.5 or 0,5": ws.Range("A6").Value = CVErr(xlErrNA): ws.Range("A7").Value = 1234.5: ws.Range("A7").NumberFormat = "#,##0.00"
    Err.Clear
    ws.Range("A1:A7").Replace what, by, whole: Note
    P what & " by " & by & ": " & Held(ws.Range("A1:A7")): Er
End Sub

Public Function Replaced() As String
    Dim ws As Worksheet, v As Variant
    On Error Resume Next
    Set ws = Fresh: ws.Range("B1").Value = 1
    R1 ws, "0.5", "1.5": R1 ws, "0,5", "1,5": R1 ws, "0,5", "1.5": R1 ws, "SUM", "MAX": R1 ws, "SUMME", "MAX": R1 ws, "TRUE", "FALSE": R1 ws, "WAHR", "FALSCH": R1 ws, "WAHR", "FALSE"
    R1 ws, "1/2/2003", "3/4/2005": R1 ws, "02.01.2003", "04.03.2005": R1 ws, "2003", "2004": R1 ws, "#N/A", "x": R1 ws, "#NV", "x": R1 ws, "1234.5", "7": R1 ws, "1234,5", "7": R1 ws, "1,234", "7": R1 ws, ",", ";": R1 ws, ".", ",": R1 ws, ",", "."
    R1 ws, 0.5, 1.5: R1 ws, 0.5, 1.5, 1: R1 ws, True, False: R1 ws, DateSerial(2003, 1, 2), DateSerial(2005, 3, 4): R1 ws, "0,5", "12.5.2003", 1: R1 ws, "0,5", "5.2.2003", 1: R1 ws, "0,5", "50%", 1: R1 ws, "0,5", "$5", 1: R1 ws, "0,5", "5 " & ChrW(8364), 1: R1 ws, "0,5", "=1,5", 1: R1 ws, "0,5", "=1.5", 1: R1 ws, "0,5", "=SUMME(1;2)", 1: R1 ws, "0,5", "=SUM(1,2)", 1
    For Each v In Array("0,5", "0.5", "SUM(", "SUMME(", "TRUE", "WAHR", "1/2/2003", "02.01.2003", "#N/A", "#NV", "1234,5", "1.234,5", "1,234.5", "B1;", "B1,")
        P v & " " & At(ws.Range("A1:A7").Find(v, , xlFormulas, xlPart)) & " " & At(ws.Range("A1:A7").Find(v, , xlValues, xlPart)): Er
    Next
    Replaced = Done()
End Function

Public Function Blanks_Replaced() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    P ws.Range("B2:B4").Replace("", "x", xlWhole): Er: P Held(ws.Range("B2:B4")): Er
    ws.Cells.Clear: ws.Range("B2").Value = 1: ws.Range("D6").Value = 2: ws.Range("A1:E8").Replace "", "x", xlWhole: Note: P Held(ws.Range("A1:E8")): Er
    ws.Cells.Clear: ws.Range("B2").Value = 1: ws.Range("D6").Value = 2: ws.Range("A1:E8").Replace "", "x", xlPart: Note: P Held(ws.Range("A1:E8")): Er
    ws.Cells.Clear: ws.Range("B2").Value = 1: ws.Range("D6").Value = 2: ws.Range("A1").Replace "", "x", xlWhole: Note: P Held(ws.Range("A1:E8")): Er
    ws.Cells.Clear: ws.Range("B2").Value = 1: ws.Range("B4").Value = 2: ws.Range("B2:B4").Replace "", 5, xlWhole: Note: P Held(ws.Range("B2:B4")): Er
    ws.Cells.Clear: ws.Range("B2:B4").Value = "q": ws.Range("B3").Locked = False: ws.Protect: P ws.Range("B2:B4").Replace("q", "s"): Er: P Held(ws.Range("B2:B4")): Er: P ws.Range("B2").Replace("q", "s"): Er: P Held(ws.Range("B2:B4")): Er: ws.Unprotect
    Blanks_Replaced = Done()
End Function

Private Sub Try(ws As Worksheet)
    Dim r As Range
    On Error Resume Next
    Set r = ws.Range("B2:C3"): Err.Clear
    r.Locked = False: Note: r.FormulaHidden = True: Note: r.NumberFormat = "0.00": Note: r.Font.Bold = True: Note: r.Interior.Color = vbRed: Note: r.Borders.LineStyle = xlContinuous: Note
    r.HorizontalAlignment = xlCenter: Note: r.MergeCells = True: Note: r.UnMerge: Note: r.Merge: Note: r.Style = "Gut": Note: r.ClearFormats: Note: r.WrapText = True: Note
    r.ColumnWidth = 20: Note: r.RowHeight = 20: Note: ws.Columns(2).Hidden = True: Note: ws.Columns(2).AutoFit: Note: ws.Rows(2).Hidden = True: Note: ws.Rows(2).Hidden = False: Note: ws.Columns(2).NumberFormat = "0": Note
    r.FormatConditions.Add xlCellValue, xlGreater, "=5": Note: r.Validation.Add xlValidateWholeNumber, , xlBetween, 1, 5: Note: r.Cells(1).AddComment "x": Note
    ws.Rows(3).Insert: Note: ws.Columns(3).Insert: Note: ws.Range("B2").Insert xlShiftDown: Note: ws.Rows(3).Delete: Note: ws.Columns(3).Delete: Note
    ws.Hyperlinks.Add r.Cells(1), "", "Data!A1": Note: r.Cells(1).Hyperlinks.Delete: Note: r.Sort r.Cells(1): Note: r.AutoFilter: Note: ws.Rows("2:3").Group: Note: ws.PageSetup.PrintArea = "A1": Note
    r.Copy ws.Range("F1"): Note: ws.Range("H1:H2").Copy ws.Range("J1"): Note: ws.Range("H1:H2").Formula = "=1": Note: ws.Range("H1").ClearContents: Note: ws.Range("H1:H2").FillDown: Note
    ws.Range("H1:H2").Locked = True: Note
End Sub

Public Function Allowed_While_Protected() As String
    Dim ws As Worksheet, i As Long
    On Error Resume Next
    For i = 0 To 6
        Set ws = Fresh: ws.Range("B2:C3").Value = 1: ws.Range("H1:J5").Locked = False: Err.Clear
        Select Case i
            Case 0: ws.Protect
            Case 1: ws.Protect AllowFormattingCells:=True
            Case 2: ws.Protect AllowFormattingColumns:=True, AllowFormattingRows:=True
            Case 3: ws.Protect AllowInsertingColumns:=True, AllowInsertingRows:=True, AllowInsertingHyperlinks:=True
            Case 4: ws.Protect AllowDeletingColumns:=True, AllowDeletingRows:=True
            Case 5: ws.Protect AllowSorting:=True, AllowFiltering:=True, AllowUsingPivotTables:=True
            Case 6: ws.Protect UserInterfaceOnly:=True
        End Select
        P "case " & i: Er: Try ws
        ws.Unprotect
    Next
    Allowed_While_Protected = Done()
End Function
