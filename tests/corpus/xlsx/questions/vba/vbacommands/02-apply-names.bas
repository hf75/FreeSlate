' Names put into formulas for what they stand for: Range.ApplyNames with its options.

Private Function Grid() As Worksheet
    Dim ws As Worksheet, n As Name
    On Error Resume Next
    For Each n In ThisWorkbook.Names: n.Delete: Next
    Set ws = Fresh
    ws.Range("A1:D4").Value = [{"","Jan","Feb","Mar";"North",1,2,3;"South",4,5,6;"West",7,8,9}]
    ThisWorkbook.Names.Add "Jan", "=Data!$B$2:$B$4"
    ThisWorkbook.Names.Add "Feb", "=Data!$C$2:$C$4"
    ThisWorkbook.Names.Add "Mar", "=Data!$D$2:$D$4"
    ThisWorkbook.Names.Add "North", "=Data!$B$2:$D$2"
    ThisWorkbook.Names.Add "South", "=Data!$B$3:$D$3"
    ThisWorkbook.Names.Add "West", "=Data!$B$4:$D$4"
    ThisWorkbook.Names.Add "Price", "=Data!$F$1"
    ws.Range("F1").Value = 10
    Err.Clear
    Set Grid = ws
End Function

' The names there are, for the calls that say more than the first argument: a missing one cannot be handed on.
Private Function Every() As Variant
    Dim n As Name, s As String
    For Each n In ThisWorkbook.Names
        If InStr(n.Name, "_xl") = 0 Then s = s & IIf(s = "", "", ",") & n.Name
    Next
    Every = Split(s, ",")
End Function

Private Sub Try(ws As Worksheet, cell As String, f As String, Optional names, Optional ignores, Optional uses, Optional noColumn, Optional noRow, Optional order, Optional last)
    Dim v As Variant, t As String
    On Error Resume Next
    ws.Range(cell).Formula = f
    Err.Clear
    v = "nothing"
    If IsMissing(names) And IsMissing(ignores) And IsMissing(uses) And IsMissing(noColumn) And IsMissing(noRow) And IsMissing(order) And IsMissing(last) Then
        v = ws.Range(cell).ApplyNames
        t = ""
    Else
        If IsMissing(names) Then names = Every
        If IsMissing(ignores) Then ignores = True
        If IsMissing(uses) Then uses = True
        If IsMissing(noColumn) Then noColumn = True
        If IsMissing(noRow) Then noRow = True
        If IsMissing(order) Then order = xlRowThenColumn
        If IsMissing(last) Then last = False
        Err.Clear
        v = ws.Range(cell).ApplyNames(names, ignores, uses, noColumn, noRow, order, last)
    End If
    t = IIf(Err.Number = 0, "", " E" & Err.Number)
    Err.Clear
    P cell & " " & f & " > " & ws.Range(cell).Formula & IIf(ws.Range(cell).Formula2 = ws.Range(cell).Formula, "", " | " & ws.Range(cell).Formula2) & " " & v & t
    ws.Range(cell).ClearContents
    Err.Clear
End Sub

Public Function Single_Cells() As String
    Dim ws As Worksheet, f As Variant
    Set ws = Grid
    For Each f In Array("=F1*2", "=$F$1*2", "=$F1*2", "=F$1*2", "=F2*2", "=5", "=SUM(F1,$F$1)", "=Data!$F$1*2", "=Data!F1", "=-F1^2", "=IF(F1>5,F1,""F1"")", "=SUM(F1:F2)", "=SUM(F1:F1)", "=Price+F1", "=OFFSET(F1,1,1)", "=INDIRECT(""F1"")", "= F1 + 1", "=ROW(F1)", "=SUM(E1:F1)", "=SUM(F:F)")
        Try ws, "H9", CStr(f)
    Next
    For Each f In Array("=F1*2", "=$F$1*2", "=$F1*2", "=F$1*2")
        Try ws, "H9", CStr(f), , False
        Try ws, "H9", CStr(f), "Price", True
    Next
    Single_Cells = Done()
End Function

Public Function Rows_And_Columns() As String
    Dim ws As Worksheet, f As Variant
    Set ws = Grid
    For Each f In Array("=B2", "=C3", "=$C$3", "=D4*2", "=SUM(B2:B4)", "=SUM(B2:D2)", "=SUM(B2:C2)", "=SUM(B2:C3)", "=SUM(B2:D4)", "=B2+C3+D4", "=B5", "=A2", "=B2:B4", "=SUM(B2:B3)", "=SUM(C2:D3)", "=C3*F1", "=-C3", "=C3^2", "=C3%", "=SUM(C3)", "=SUM(C3,B2:D2)", "=C3:C3", "=SUM(B:B)", "=SUM(C3:D4)*2")
        Try ws, "H9", CStr(f)
    Next
    For Each f In Array("=B2", "=C3", "=SUM(B2:C2)")
        Try ws, "H9", CStr(f), , , False
        Try ws, "H9", CStr(f), , , True, , , xlColumnThenRow
        Try ws, "H9", CStr(f), , , True, , , xlRowThenColumn
        Try ws, "H9", CStr(f), , False
    Next
    Rows_And_Columns = Done()
End Function

Public Function Left_Out() As String
    Dim ws As Worksheet, f As Variant, c As Variant
    Set ws = Grid
    For Each c In Array("C9", "H3", "H9", "C3")
        For Each f In Array("=C3*2", "=C2+D3")
            If c <> "C3" Then
                Try ws, CStr(c), CStr(f)
                Try ws, CStr(c), CStr(f), , , , False
                Try ws, CStr(c), CStr(f), , , , , False
                Try ws, CStr(c), CStr(f), , , , False, False
                Try ws, CStr(c), CStr(f), , , , False, False, xlColumnThenRow
            End If
        Next
    Next
    Try ws, "C9", "=SUM(C3)"
    Try ws, "H3", "=SUM(C3)"
    Try ws, "H3", "=SUM(C2:C4)"
    Try ws, "H3", "=SUM(B3:C3)"
    Try ws, "C9", "=SUM(C2:C3)"
    Left_Out = Done()
End Function

Public Function Names_Given() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Grid
    Try ws, "H9", "=C3+F1", Array("Price")
    Try ws, "H9", "=C3+F1", Array("Feb")
    Try ws, "H9", "=C3+F1", Array("South")
    Try ws, "H9", "=C3+F1", Array("Feb", "South")
    Try ws, "H9", "=C3+F1", Array("South", "Feb")
    Try ws, "H9", "=C3+F1", Array("Nobody")
    Try ws, "H9", "=C3+F1", Array("Price", "Nobody")
    Try ws, "H9", "=C3+F1", "price"
    Try ws, "H9", "=C3+F1", "Jan"
    Try ws, "H3", "=C3+F1", Array("Feb")
    Try ws, "C9", "=C3+F1", Array("Feb")
    Try ws, "C9", "=C3+F1", Array("South")
    Try ws, "H3", "=C3+F1", Array("South")
    Try ws, "H9", "=C3+F1", 5
    Try ws, "H9", "=C3+F1", "Price,Feb"
    Try ws, "H9", "=C3+F1", ThisWorkbook.names("Price")
    Try ws, "H9", "=C3+F1", "Price", , , , , , True
    Try ws, "H9", "=C3+F1", "Feb", , , , , , False
    Names_Given = Done()
End Function

Public Function Kinds_Of_Names() As String
    Dim ws As Worksheet, other As Worksheet
    On Error Resume Next
    Set ws = Grid
    Set other = ThisWorkbook.Worksheets.Add(After:=ws): other.name = "Other"
    ws.Activate
    ThisWorkbook.names.Add "Alpha", "=Data!$F$3": ThisWorkbook.names.Add "Beta", "=Data!$F$3": ThisWorkbook.names.Add "Omega", "=Data!$F$3"
    Try ws, "H9", "=F3"
    Try ws, "H9", "=F3", Array("Beta", "Alpha")
    Try ws, "H9", "=F3", Array("Omega", "Beta")
    ws.names.Add "Own", "=Data!$F$4"
    Try ws, "H9", "=F4"
    Try other, "H9", "=Data!F4"
    Try other, "H9", "=Data!F1"
    Try other, "H9", "=Data!$C$3"
    Try other, "H9", "=F1"
    ThisWorkbook.names.Add "Far", "=Other!$A$1": other.Range("A1").Value = 3
    Try ws, "H9", "=Other!A1+1"
    Try ws, "H9", "=A1+1"
    Try other, "H9", "=A1+1"
    ws.Range("B2").Select
    ThisWorkbook.names.Add "Beside", "=Data!A2"
    ThisWorkbook.names.Add "Mixed", "=Data!$G2"
    Try ws, "H9", "=G9"
    Try ws, "H9", "=G9", , False
    Try ws, "H9", "=$G9", , False
    Try ws, "H9", "=$G9"
    Try ws, "H9", "=$G$9"
    ThisWorkbook.names.Add "Rate", "=0.19": ThisWorkbook.names.Add "Twice", "=Data!$F$5*2": ThisWorkbook.names.Add "Two", "=Data!$F$6,Data!$F$8"
    Try ws, "H9", "=0.19+F5*2"
    Try ws, "H9", "=SUM(F6,F8)"
    Try ws, "H9", "=SUM((F6,F8))"
    ThisWorkbook.names.Add "Hidden_one", "=Data!$F$7", False
    Try ws, "H9", "=F7"
    ThisWorkbook.names.Add "Whole", "=Data!$K:$K": ThisWorkbook.names.Add "Line", "=Data!$20:$20"
    Try ws, "H9", "=SUM(K:K)"
    Try ws, "H9", "=K5"
    Try ws, "H20", "=K20"
    Try ws, "K9", "=K20"
    Try ws, "H9", "=SUM(20:20)"
    Kinds_Of_Names = Done()
End Function

Public Function Several_Cells() As String
    Dim ws As Worksheet, n As Name
    On Error Resume Next
    Set ws = Grid
    ws.Range("H1:H3").Formula = "=F1": ws.Range("I1").Formula = "=$F$1": ws.Range("J1").Value = "F1": ws.Range("H5:H6").FormulaArray = "=B2:B3*$F$1"
    P ws.Range("H1").ApplyNames: Er: P Held(ws.Range("H1:J3")): Er
    P ws.Range("H1:J3").ApplyNames: Er: P Held(ws.Range("H1:J3")): Er
    P ws.Range("H1:J3").ApplyNames: Er
    P ws.Range("H5").ApplyNames: Er: P ws.Range("H5").FormulaArray: Er: P ws.Range("H6").Formula: Er
    P ws.Range("H5:H6").ApplyNames: Er: P ws.Range("H5").FormulaArray: Er: P ws.Range("H6").Formula: Er
    ws.Range("L1").Formula2 = "=B2:B4*F1": P ws.Range("L1").ApplyNames: Er: P ws.Range("L1").Formula2: Er
    ws.Range("H1").Formula = "=F1": ws.Range("K1").Formula = "=F1": P ws.Range("H1,K1").ApplyNames: Er: P Held(ws.Range("H1:K1")): Er
    P ws.Range("A1").ApplyNames: Er
    P ws.Range("Z1").ApplyNames: Er
    ws.Range("H1").Formula = "=F1": ws.Protect: P ws.Range("H1").ApplyNames: Er: ws.Unprotect
    ws.Range("H1").Formula = "=F1": P ws.Cells.ApplyNames: Er: P ws.Range("H1").Formula: Er
    For Each n In ThisWorkbook.names: n.Delete: Next: Err.Clear
    P ws.Range("H1").ApplyNames: Er
    Several_Cells = Done()
End Function

' Where one of the two names may be left out: in the column (row) of the cell, and only where a formula of old took one value.
Public Function Values_Or_Ranges() As String
    Dim ws As Worksheet, f As Variant
    On Error Resume Next
    Set ws = Grid
    For Each f In Array("=C3", "=(C3)", "=-C3", "=C3%", "=C3&""x""", "=IF(C3>1,C3,0)", "=IF(TRUE,C3)", "=ROUND(C3,1)", "=INDEX(C3,1)", "=SUM(C3*2)", "=SUMPRODUCT(C3*2)", "=MAX(C3,1)", "=ROW(C3)", "=COUNTIF(C3,1)", "=VLOOKUP(C3,A1:B2,1)", "=LEN(C3)", "=CHOOSE(1,C3)", "=IFERROR(C3,0)", "=TEXT(C3,""0"")", "=AND(C3,TRUE)", "=NPV(0.1,C3)", "=SUM(IF(C3>1,C3))", "=C3=C2", "=T(C3)", "=ISBLANK(C3)", "=TRANSPOSE(C3)")
        Try ws, "C9", CStr(f), Array("Feb", "South", "North")
        Try ws, "H3", CStr(f), Array("Feb", "South", "North")
    Next
    ws.Range("C9").Formula = "=C3*2": ws.Range("C9").ApplyNames Array("Feb", "South", "North"), True, True, True, True, xlRowThenColumn, False: Er
    P ws.Range("C9").HasSpill: Er: P ws.Range("C9").Formula2: Er: P ws.Range("C9").Value: Er: P ws.Range("D9").Value: Er: P ws.Range("C9").HasArray: Er
    ws.Range("C9").Formula2 = "=C3:C4*2": ws.Range("C9").ApplyNames Array("Feb", "South", "North", "West"), True, True, True, True, xlRowThenColumn, False: Er
    P ws.Range("C9").Formula2: Er: P ws.Range("C9").HasSpill: Er
    Values_Or_Ranges = Done()
End Function

Public Function Which_Name() As String
    Dim ws As Worksheet, all As Variant
    On Error Resume Next
    Set ws = Grid
    ThisWorkbook.Names.Add "Alpha", "=Data!$F$3": ThisWorkbook.Names.Add "Beta", "=Data!$F$3": ThisWorkbook.Names.Add "Omega", "=Data!$F$3"
    Try ws, "H9", "=F3", Array("Alpha", "Beta")
    Try ws, "H9", "=F3", Array("Alpha", "Omega", "Beta")
    Try ws, "H9", "=F3", Array("Beta", "Alpha", "Omega")
    ThisWorkbook.Names.Add "Wide", "=Data!$A$3:$E$3": ThisWorkbook.Names.Add "Block", "=Data!$B$2:$C$3": ThisWorkbook.Names.Add "Tall", "=Data!$C$1:$C$9": ThisWorkbook.Names.Add "Cross", "=Data!$C$3"
    Try ws, "H9", "=C3", Array("Block", "South")
    Try ws, "H9", "=C3", Array("Block", "Feb")
    Try ws, "H9", "=C3", Array("Block", "Feb", "South")
    Try ws, "H9", "=C3", Array("Wide", "Feb", "South")
    Try ws, "H9", "=C3", Array("South", "Feb", "Wide")
    Try ws, "H9", "=C3", Array("South", "Feb", "Tall")
    Try ws, "H9", "=C3", Array("Tall", "Feb", "South")
    Try ws, "H9", "=C3", Array("Tall", "Feb", "South", "Cross")
    Try ws, "H9", "=SUM(C3:C4)", Array("Cross", "Feb", "West")
    Try ws, "H9", "=SUM(C3:C4)", Array("Feb", "West")
    Try ws, "H9", "=SUM(B2:C3)", Array("Block")
    Try ws, "H9", "=SUM(C2:C5)", Array("North", "Feb")
    Try ws, "H9", "=SUM($C3:C$4)", Array("Cross", "Feb", "West"), False
    Try ws, "H9", "=SUM($B$2:$B$4)+SUM(B2:B4)", Array("Jan"), False
    Try ws, "H9", "=$C$3+C3+$C3", Array("Feb", "South"), False
    Try ws, "H9", "=SUM(C4:C3)", Array("Cross", "Feb", "West")
    Try ws, "H9", "=SUM(C3 B3:D3)", Array("Cross", "South")
    Try ws, "H9", "=SUM(C3:INDEX(C:C,4))", Array("Cross")
    Try ws, "H9", "=LET(x,C3,x+C3)", Array("Cross")
    Try ws, "H9", "=C3#", Array("Cross")
    Try ws, "H9", "=SUM(C3:C3:C4)", Array("Cross")
    Try ws, "H9", "=SUM(C3,C3)", Array("Cross")
    Try ws, "C9", "=SUM(C3:C4)+C4", Array("West", "Cross")
    Which_Name = Done()
End Function

Public Function Elsewhere() As String
    Dim ws As Worksheet, other As Worksheet
    On Error Resume Next
    Set ws = Grid
    Set other = ThisWorkbook.Worksheets.Add(After:=ws): other.Name = "Other"
    ThisWorkbook.Names.Add "Far", "=Other!$A$1": ws.Names.Add "Own", "=Data!$F$4": other.Names.Add "Own", "=Other!$F$4"
    Try other, "H9", "=Data!F1", Array("Price")
    Try other, "H9", "=Data!$C$3", Array("Feb", "South")
    Try other, "H9", "=A1", Array("Far")
    Try other, "H9", "=F1", Array("Price")
    Try other, "H9", "=F4", Array("Own")
    Try other, "H9", "=F4", Array("Data!Own")
    Try ws, "H9", "=F4", Array("Own")
    Try ws, "H9", "=F4", Array("Data!Own")
    Try ws, "H9", "=Other!A1", Array("Far")
    Try ws, "H9", "=A1", Array("Far")
    Try ws, "H9", "=Data!F1", Array("Price")
    Try ws, "H9", "=SUM(Data!F1:F2)", Array("Price")
    ws.Activate: ws.Range("H9").Select
    ThisWorkbook.Names.Add "Beside", "=Data!G9"
    ThisWorkbook.Names.Add "Mixed", "=Data!$G9"
    Try ws, "H9", "=G9", Array("Beside")
    Try ws, "H9", "=G9", Array("Beside"), False
    Try ws, "H9", "=$G$9", Array("Beside")
    Try ws, "H9", "=$G9", Array("Mixed"), False
    Try ws, "H9", "=$G9", Array("Mixed")
    ws.Range("A1").Select
    Try ws, "H9", "=G9", Array("Beside")
    ' All names at once, and the names defined last.
    Try ws, "H9", "=C3+F1+F4", , True
    Try ws, "H9", "=C3+F1", "Feb", , , , , , True
    ThisWorkbook.Names("Price").RefersTo = "=Data!$F$2"
    Try ws, "H9", "=F2"
    ThisWorkbook.Names("South").Name = "Sud"
    Try ws, "H9", "=F2+SUM(B3:D3)"
    ThisWorkbook.Names("Far").Delete
    Try ws, "H9", "=F2+SUM(B3:D3)"
    ws.Range("K1:L2").Value = [{"Erste","Zweite";1,2}]: ws.Range("K1:L2").CreateNames True, False, False, False: Err.Clear
    Try ws, "H9", "=F2+K2+L2"
    Elsewhere = Done()
End Function
