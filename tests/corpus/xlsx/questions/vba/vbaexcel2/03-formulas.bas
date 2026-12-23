' Formulas in all notations, arrays of them, spills, what depends on what.
'== Questions
Option Explicit

Private Function All(c As Range) As String
    All = Show(c.Formula) & " | " & Show(c.Formula2) & " | " & Show(c.FormulaR1C1) & " | " & Show(c.Formula2R1C1) & " | " & Show(c.FormulaLocal) & " | " & Show(c.FormulaR1C1Local) & " | " & Show(c.Value)
End Function

Public Function Notations() As String
    Dim ws As Worksheet, v As Variant, c As Range
    On Error Resume Next
    Set ws = Fresh: Set c = ws.Range("C5")
    ws.Range("A1:A3").Value = 2
    For Each v In Array("=A1+1", "=$A$1*2", "=SUM(A1:A3)", "=SUM($A$1:A3,5)", "=A1:A3", "=IF(A1>1,""yes"",""no"")", "=1.5+A1", "=Data!A1", "=Sheet1!B2", "=SUM(A:A)", "=SUM(1:2)", "=TRUE", "=#N/A", "={1,2;3,4}", "=ROUND(A1,2)", "=UNIQUE(A1:A3)", "=XLOOKUP(2,A1:A3,A1:A3)", "=SUM((A1:A2,A3))", "=A1 A1:B2", "=-A1%", "=C5", "=LET(x,A1,x+1)", "=SEQUENCE(2)", "=C5+1", "=A1#", "=@A1:A9", "=VLOOKUP(2,A1:B3,1,FALSE)", "=TEXT(A1,""0.00"")", "=Missing1", "=FOO(1)", "=A1&""x""", "=ROW()", "=TODAY()*0", "=INDEX(A1:A3,2)")
        c.Clear
        c.Formula = v
        P v & " > " & All(c): Er
    Next
    c.Clear
    Notations = Done()
End Function

Public Function Notations2() As String
    Dim ws As Worksheet, v As Variant, c As Range
    On Error Resume Next
    Set ws = Fresh: Set c = ws.Range("C5")
    ws.Range("A1:A3").Value = 2
    For Each v In Array("=A1+1", "=A1:A3", "=A1:A3*2", "=UNIQUE(A1:A3)", "=SUM(A1:A3*2)", "={1,2;3,4}", "=@A1:A9", "=ROW(1:2)", "=INDEX(A1:A3,2)", "=IF(A1:A3>1,1,0)", "=LEN(A1:A3)", "=TRANSPOSE(A1:A3)", "=C5#")
        c.Clear
        c.Formula2 = v
        P v & " > " & All(c): Er
        P c.HasSpill & " " & c.HasArray & " " & c.HasFormula: Er
        P c.SpillingToRange.Address: Er
        P c.Offset(1, 0).HasSpill & " " & c.Offset(1, 0).HasFormula & " " & Show(c.Offset(1, 0).Formula) & " " & Show(c.Offset(1, 0).Value): Er
        P c.Offset(1, 0).SpillParent.Address: Er
    Next
    Notations2 = Done()
End Function

Public Function In_R1C1() As String
    Dim ws As Worksheet, v As Variant, c As Range
    On Error Resume Next
    Set ws = Fresh: Set c = ws.Range("C5")
    ws.Range("A1:A9").Value = 2
    For Each v In Array("=R1C1", "=RC", "=R[-1]C", "=RC[-1]", "=R[-4]C[-2]", "=R[1]C[1]", "=SUM(R1C1:R3C1)", "=SUM(R[-4]C:R[-1]C)", "=R1C[-2]", "=R[-4]C1", "=SUM(C1)", "=SUM(C[-2])", "=SUM(R1)", "=SUM(R[-1])", "=SUM(R1:R2)", "=SUM(C1:C2)", "=SUM(C1:C[-1])", "=Data!R1C1", "=SUM(Sheet1!R1C1:R2C2)", "=R[-5]C", "=RC[-3]", "=A1", "=SUM(A1:A2)", "=R1C1+""R1C1""", "=1+2", "=R1", "=C", "=R", "=R1C1:R3C1", "=R[0]C[1]", "=IF(R1C1=2,RC[-1],R[1]C)", "=ROW(R1C1)", "text", 5, "=SUM(R[-1]C[-1]:R[1]C[-1])")
        c.Clear
        c.FormulaR1C1 = v
        P v & " > " & All(c): Er
    Next
    c.Clear
    ws.Range("B2:C3").FormulaR1C1 = "=RC1*2"
    P Held(ws.Range("B2:C3")): Er
    P ws.Range("B2:C3").FormulaR1C1: Er
    ws.Range("D1:D3").FormulaR1C1 = "=SUM(RC[-3]:R3C[-3])"
    P Held(ws.Range("D1:D3")): Er
    ActiveCell.FormulaR1C1 = "Total"
    P ws.Range("A1").Value: Er
    ws.Range("F9").Select
    ActiveCell.FormulaR1C1 = "=SUM(R[-8]C[-5]:R[-1]C[-5])"
    P ActiveCell.Formula: Er
    P ActiveCell.Value: Er
    ws.Range("F9:G9").FormulaR1C1 = Array("=R[-8]C", "=RC[-1]")
    P Held(ws.Range("F9:G9")): Er
    In_R1C1 = Done()
End Function

Public Function Local_() As String
    Dim ws As Worksheet, v As Variant, c As Range
    On Error Resume Next
    Set ws = Fresh: Set c = ws.Range("C5")
    ws.Range("A1:A3").Value = 2
    For Each v In Array("=SUMME(A1:A3)", "=SUMME(A1;5)", "=SUM(A1:A3)", "=WENN(A1>1;""ja"";""nein"")", "=1,5+A1", "=WAHR", "=RUNDEN(A1;2)", "={1.2;3.4}", "5,5", "1.234,5", "24.12.2003", "5 %", "WAHR", "#NV", "=#NV", "1/2", "text", "=SVERWEIS(2;A1:B3;1;FALSCH)", "'5", "4:05", "=TEXT(A1;""0,00"")", "=SUMME(A1,5)", "12,5%", "1.2.2003", "2. Mai 2003")
        c.Clear
        c.FormulaLocal = v
        P v & " > " & All(c) & " " & c.NumberFormat & " " & c.NumberFormatLocal: Er
    Next
    For Each v In Array("=SUMME(Z1S1:Z3S1)", "=Z1S1", "=ZS(-1)", "=Z(-1)S", "=SUMME(S(-2))", "=Z1S1*1,5")
        c.Clear
        c.FormulaR1C1Local = v
        P v & " > " & All(c): Er
    Next
    c.Clear
    c.Formula2Local = "=A1:A3*1,5"
    P All(c): Er
    c.Formula2R1C1Local = "=Z1S1:Z3S1*2"
    P All(c): Er
    c.Formula2R1C1 = "=R1C1:R3C1*2"
    P All(c): Er
    Local_ = Done()
End Function

Public Function To_Ranges() As String
    Dim ws As Worksheet, v As Variant, a(1 To 2, 1 To 2) As Variant
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = 1: ws.Range("A2").Value = 2: ws.Range("A3").Value = 3
    ws.Range("B1:B3").Formula = "=A1*2"
    P Held(ws.Range("A1:B3")): Er
    ws.Range("C1:D3").Formula = "=$A1+C$1"
    P Held(ws.Range("C1:D3")): Er
    ws.Range("F2:F4").Formula = "=A1"
    P Held(ws.Range("F2:F4")): Er
    ws.Range("H1:H2,J3").Formula = "=A1"
    P Held(ws.Range("H1:J3")): Er
    ws.Range("B1:B3").Value = "=A1*3"
    P Held(ws.Range("B1:B3")): Er
    ws.Range("B1:B3").Value2 = "=A1*4"
    P Held(ws.Range("B1:B3")): Er
    ws.Range("B1:B3").Formula = Array("=A1", "=A2", "=A3")
    P Held(ws.Range("B1:D3")): Er
    a(1, 1) = "=A1": a(1, 2) = "=A2": a(2, 1) = 5: a(2, 2) = "x"
    ws.Range("L1:M2").Formula = a
    P Held(ws.Range("L1:M2")): Er
    ws.Range("L1:M2").Value = a
    P Held(ws.Range("L1:M2")): Er
    P ws.Range("L1:M2").Formula: Er
    P ws.Range("L1:M2").FormulaR1C1: Er
    P ws.Range("L1:M2").HasFormula: Er
    P ws.Range("L1:M1").HasFormula: Er
    P ws.Range("L2:M2").HasFormula: Er
    P ws.Range("L1").HasFormula: Er
    P ws.Range("Z1").HasFormula: Er
    P ws.Range("L1:L2,M1").HasFormula: Er
    v = ws.Range("L1:M2").Formula
    ws.Range("O5:P6").Formula = v
    P Held(ws.Range("O5:P6")): Er
    ws.Range("O5:P6").FormulaR1C1 = ws.Range("L1:M2").FormulaR1C1
    P Held(ws.Range("O5:P6")): Er
    ws.Range("A1").Formula = "": P ws.Range("A1").Value: Er
    ws.Range("A1").Formula = "5": P ws.Range("A1").Value: Er
    ws.Range("A1").Formula = 5: P ws.Range("A1").Value: Er
    ws.Range("A1").Formula = #1/2/2003#: P ws.Range("A1").Value: Er: P ws.Range("A1").NumberFormat: Er
    ws.Range("A1").Formula = True: P ws.Range("A1").Value: Er
    ws.Range("A1").Formula = "1/2/2003": P ws.Range("A1").Value: Er
    ws.Range("A2").Formula = "abc": P ws.Range("A2").Formula: Er: P ws.Range("A2").HasFormula: Er
    ws.Range("A2").Formula = "'=A1": P ws.Range("A2").Formula: Er: P ws.Range("A2").PrefixCharacter: Er
    ws.Range("A3").NumberFormat = "@": ws.Range("A3").Formula = "=A2": P ws.Range("A3").Formula: Er: P ws.Range("A3").HasFormula: Er: P ws.Range("A3").Value: Er
    ws.Range("A3").Formula = "=1+1": P ws.Range("A3").Formula: Er: P ws.Range("A3").Value: Er
    ws.Range("A3").NumberFormat = "General": P ws.Range("A3").Value: Er
    ws.Range("A3").Formula = ws.Range("A3").Formula: P ws.Range("A3").Value: Er
    P ws.Range("A1:B2,D4").Formula: Er
    To_Ranges = Done()
End Function

Public Function Array_Formulas() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = 1: ws.Range("A2").Value = 2: ws.Range("A3").Value = 3
    ws.Range("C1:C3").FormulaArray = "=A1:A3*2"
    P Held(ws.Range("C1:C3")): Er
    P ws.Range("C1:C3").FormulaArray: Er
    P ws.Range("C2").FormulaArray: Er
    P ws.Range("C2").Formula: Er
    P ws.Range("C2").Formula2: Er
    P ws.Range("C2").FormulaR1C1: Er
    P ws.Range("C2").FormulaLocal: Er
    P ws.Range("C2").HasArray: Er
    P ws.Range("C2").HasFormula: Er
    P ws.Range("C2").CurrentArray.Address: Er
    P ws.Range("C1:C3").HasArray: Er
    P ws.Range("C1:D3").HasArray: Er
    P ws.Range("A1").HasArray: Er
    P ws.Range("A1").CurrentArray.Address: Er
    P ws.Range("A1").FormulaArray: Er
    P ws.Range("A1:A2").FormulaArray: Er
    P ws.Range("C1:D3").FormulaArray: Er
    ws.Range("C2").ClearContents: P Held(ws.Range("C1:C3")): Er
    ws.Range("C2").Formula = "=1": P Held(ws.Range("C1:C3")): Er
    ws.Rows(2).Delete: P Held(ws.Range("C1:C3")): Er
    ws.Rows(2).Insert: P Held(ws.Range("C1:C3")): Er
    ws.Range("C1:C3").ClearContents: P Held(ws.Range("C1:C3")): Er
    ws.Range("D1").FormulaArray = "=SUM(A1:A3*2)": P Show(ws.Range("D1").Formula) & Show(ws.Range("D1").Formula2) & Show(ws.Range("D1").Value) & Show(ws.Range("D1").HasArray): Er
    ws.Range("D2").FormulaArray = "=SUM(R1C1:R3C1*2)": P Show(ws.Range("D2").Formula) & Show(ws.Range("D2").Value): Er
    ws.Range("D3").FormulaArray = "=A1:A3": P Show(ws.Range("D3").Formula) & Show(ws.Range("D3").Value): Er
    ws.Range("E1:F2").FormulaArray = "=5": P Held(ws.Range("E1:F2")): Er
    ws.Range("E1:F2").FormulaArray = "abc": P Held(ws.Range("E1:F2")): Er
    ws.Range("E1:F2").FormulaArray = 7: P Held(ws.Range("E1:F2")): Er: P ws.Range("E1").HasArray: Er
    ws.Range("E1:F3").FormulaArray = "={1,2;3,4}": P Held(ws.Range("E1:F3")): Er
    ws.Range("E2").CurrentArray.Clear: P Held(ws.Range("E1:F3")): Er
    ws.Range("E1:E2").FormulaArray = "=Fehler(": P Held(ws.Range("E1:F3")): Er
    ws.Range("H1").FormulaArray = "=" & String$(250, "1") & "+1": P Len(ws.Range("H1").Formula): Er
    ws.Range("H1").FormulaArray = "=" & Left$(Replace(Space$(200), " ", "1+"), 251) & "1": P Len(ws.Range("H1").Formula): Er
    ws.Range("H1").FormulaArray = "=" & Left$(Replace(Space$(200), " ", "1+"), 259) & "1": P Len(ws.Range("H1").Formula): Er
    Set r = ws.Range("J1:J3"): r.Formula2 = "=A1:A3": P Held(r): Er: P r.HasArray: Er: P r.HasFormula: Er
    r.ClearContents
    ws.Range("J1").Formula2 = "=A1:A3": P Held(r): Er: P r.HasArray: Er: P r.HasFormula: Er: P ws.Range("J2").HasFormula: Er: P ws.Range("J2").Formula: Er: P ws.Range("J2").Value: Er
    P ws.Range("J2").CurrentArray.Address: Er: P ws.Range("J1").SavedAsArray: Er: P ws.Range("J2").HasSpill: Er: P ws.Range("J1:J3").HasSpill: Er: P ws.Range("J1:J4").HasSpill: Er: P ws.Range("A1").HasSpill: Er
    ws.Range("J2").Value = 9: P ws.Range("J1").Value: Er: P ws.Range("J1").Text: Er: P ws.Range("J3").Value: Er: P ws.Range("J1").HasSpill: Er
    ws.Range("J2").ClearContents: P Held(r): Er
    P ws.Range("A1").SpillingToRange.Address: Er: P ws.Range("A1").SpillParent.Address: Er
    Array_Formulas = Done()
End Function

Public Function Dependents_And_Precedents() As String
    Dim ws As Worksheet, one As Worksheet
    On Error Resume Next
    Set ws = Fresh: Set one = ThisWorkbook.Worksheets("Sheet1")
    ws.Range("A1").Value = 1
    ws.Range("B1").Formula = "=A1+1"
    ws.Range("C1").Formula = "=B1+A1"
    ws.Range("D1").Formula = "=SUM(A1:C1)"
    ws.Range("A5").Formula = "=D1"
    ws.Range("E5").Formula = "=Sheet1!A1+F5"
    one.Range("H9").Formula = "=Data!A1"
    P ws.Range("A1").Dependents.Address: Er
    P ws.Range("A1").DirectDependents.Address: Er
    P ws.Range("A5").Precedents.Address: Er
    P ws.Range("A5").DirectPrecedents.Address: Er
    P ws.Range("D1").Precedents.Address: Er
    P ws.Range("D1").DirectPrecedents.Address: Er
    P ws.Range("A1").Precedents.Address: Er
    P ws.Range("A5").Dependents.Address: Er
    P ws.Range("E5").Precedents.Address: Er
    P ws.Range("E5").DirectPrecedents.Address: Er
    P ws.Range("B1:C1").DirectPrecedents.Address: Er
    P ws.Range("B1:C1").DirectDependents.Address: Er
    P ws.Range("A1:D1").Dependents.Address: Er
    P ws.Range("F5").Dependents.Address: Er
    one.Range("H9").ClearContents
    ws.Range("A1:A3").FormulaR1C1 = "=R[4]C[4]"
    P ws.Range("A1:A3").DirectPrecedents.Address: Er
    Dependents_And_Precedents = Done()
End Function

Public Function Calculation_() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = 1: ws.Range("B1").Formula = "=A1*2"
    P ws.Range("B1").Value: Er
    Application.Calculation = xlCalculationManual
    ws.Range("A1").Value = 5
    P ws.Range("B1").Value: Er
    ws.Range("B1").Calculate
    P ws.Range("B1").Value: Er
    ws.Range("A1").Value = 6: ws.Range("C1").Formula = "=B1+1"
    P ws.Range("C1").Value: Er
    ws.Range("C1").Calculate
    P ws.Range("C1").Value: Er
    P ws.Range("B1").Value: Er
    ws.Calculate
    P ws.Range("C1").Value: Er
    ws.Range("A1").Value = 7
    ws.Range("B1:C1").CalculateRowMajorOrder
    P ws.Range("C1").Value: Er
    ws.Range("B1").Dirty
    P ws.Range("B1").Value: Er
    Application.Calculate
    P ws.Range("C1").Value: Er
    ws.Range("A1").Value = 8
    Application.Calculation = xlCalculationAutomatic
    P ws.Range("C1").Value: Er
    ws.Range("D1").Formula = "=RAND()"
    P ws.Range("D1").Value < 1: Er
    Calculation_ = Done()
End Function

' Changing references: what a formula's text says after edits of a macro.
Public Function After_Edits() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = 1: ws.Range("A2").Value = 2: ws.Range("A3").Value = 3: ws.Range("C1").Formula = "=SUM(A1:A3)": ws.Range("C2").Formula = "=$A$3"
    ws.Rows(2).Insert
    P ws.Range("C1").Formula: Er
    P ws.Range("C3").Formula: Er
    ws.Rows("2:3").Delete
    P ws.Range("C1").Formula: Er
    ws.Columns(1).Insert
    P ws.Range("D1").Formula: Er
    ws.Columns(2).Delete
    P ws.Range("C1").Formula: Er
    ws.Range("E1").Formula = "=F1": ws.Range("E1").Cut ws.Range("G5")
    P ws.Range("G5").Formula: Er
    ws.Range("G5").Copy ws.Range("H7")
    P ws.Range("H7").Formula: Er
    ws.Name = "Else where"
    ThisWorkbook.Worksheets("Sheet1").Range("A1").Formula = "='Else where'!A1"
    P ThisWorkbook.Worksheets("Sheet1").Range("A1").Formula: Er
    ws.Name = "Data"
    P ThisWorkbook.Worksheets("Sheet1").Range("A1").Formula: Er
    P ThisWorkbook.Worksheets("Sheet1").Range("A1").FormulaR1C1: Er
    ThisWorkbook.Worksheets("Sheet1").Range("A1").Clear
    After_Edits = Done()
End Function
