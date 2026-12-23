' The names of cells by the cells: Range.Name, ListNames, CreateNames.
Option Explicit
Private s As Worksheet

Public Function GivenNames() As String
    Dim r As Variant
    On Error Resume Next
    Set s = Sheet1
    r = Empty: r = s.Range("A1").Name.Name: P r
    r = Empty: r = s.Range("A1").Name: P r
    s.Range("A1").Name = "beta": P 0
    r = Empty: r = s.Range("A1").Name.Name: P r
    Set r = Nothing: Set r = s.Range("A1").Name: P r
    r = Empty: r = s.Range("A1").Name: P r
    r = Empty: r = s.Range("A1").Name.Parent.Name = ThisWorkbook.Name: P r
    s.Range("A1").Name = "alpha": P 0
    r = Empty: r = s.Range("A1").Name.Name: P r
    r = Empty: r = ThisWorkbook.Names.Count: P r
    s.Range("A1").Name = "gamma": P 0
    r = Empty: r = s.Range("A1").Name.Name: P r
    s.Range("A1:B2").Name = "block": P 0
    r = Empty: r = s.Range("A1:B2").Name.Name: P r
    r = Empty: r = s.Range("A1").Name.Name: P r
    r = Empty: r = s.Range("B2").Name.Name: P r
    s.Range("C1").Name = s.Name & "!own": P 0
    r = Empty: r = s.Range("C1").Name.Name = s.Name & "!own": P r
    r = Empty: r = s.Range("C1").Name.Parent.Name = s.Name: P r
    s.Range("C1").Name = "alsoforall": P 0
    r = Empty: r = s.Range("C1").Name.Name = s.Name & "!own": P r
    s.Range("E1,G1").Name = "two": P 0
    r = Empty: r = Replace(s.Range("E1,G1").Name.RefersTo, s.Name, "Sheet"): P r
    r = Empty: r = s.Range("E1").Name.Name: P r
    r = Empty: r = s.Range("G1,E1").Name.Name: P r
    s.Range("D1").Name = "beta": P 0
    r = Empty: r = Replace(ThisWorkbook.Names("beta").RefersTo, s.Name, "Sheet"): P r
    s.Range("D2").Name = "not valid": P 0
    s.Range("D2").Name = "A1": P 0
    s.Range("D2").Name = "R1C1": P 0
    s.Range("D2").Name = 5: P 0
    s.Range("D2").Name = "": P 0
    s.Range("D2").Name = "Nowhere!there": P 0
    r = Empty: r = s.Range("D2").Name.Name: P r
    s.Range("D2").Name = ThisWorkbook.Names("beta"): P 0
    r = Empty: r = ThisWorkbook.Names.Count: P r
    s.Range("D1").Name.Delete: P 0
    r = Empty: r = s.Range("D1").Name.Name: P r
    GivenNames = Done()
End Function

Public Function FoundNames() As String
    Dim r As Variant
    On Error Resume Next
    Set s = Sheet1
    ThisWorkbook.Names.Add "moving", "=" & s.Name & "!H1": P 0
    r = Empty: r = s.Range("H1").Name.Name: P r
    ThisWorkbook.Names.Add "worked", "=OFFSET(" & s.Name & "!$I$1,0,0)": P 0
    r = Empty: r = s.Range("I1").Name.Name: P r
    ThisWorkbook.Names.Add "hid", "=" & s.Name & "!$J$1", False: P 0
    r = Empty: r = s.Range("J1").Name.Name: P r
    s.Columns(11).Name = "whole": P 0
    r = Empty: r = s.Range("K:K").Name.Name: P r
    r = Empty: r = Replace(s.Columns(11).Name.RefersTo, s.Name, "Sheet"): P r
    s.Rows(20).Name = "line": P 0
    r = Empty: r = Replace(s.Rows(20).Name.RefersTo, s.Name, "Sheet"): P r
    s.Cells.Name = "all": P 0
    r = Empty: r = Replace(s.Cells.Name.RefersTo, s.Name, "Sheet"): P r
    s.Range("L1:L3").Name = "z.b": P 0
    s.Range("L1:L3").Name = "Z_b": P 0
    s.Range("L1:L3").Name = "z\b": P 0
    r = Empty: r = s.Range("L1:L3").Name.Name: P r
    r = Empty: r = s.Range("L1:L3").Name.Index: P r
    Sheets.Add After:=s: P 0
    ActiveSheet.Range("L1:L3").Name = ActiveSheet.Name & "!here": P 0
    r = Empty: r = ActiveSheet.Range("L1:L3").Name.Name = ActiveSheet.Name & "!here": P r
    r = Empty: r = s.Range("L1:L3").Name.Name: P r
    ActiveSheet.Range("M1").Name = s.Name & "!there": P 0
    r = Empty: r = ActiveSheet.Range("M1").Name.Name = s.Name & "!there": P r
    r = Empty: r = ActiveSheet.Range("M1").Name.Parent.Name = s.Name: P r
    s.PageSetup.PrintArea = "$A$1:$C$9": P 0
    r = Empty: r = Replace(s.Range("A1:C9").Name.Name, s.Name, "Sheet"): P r
    FoundNames = Done()
End Function

Public Function Lists() As String
    Dim r As Variant
    On Error Resume Next
    Set s = Sheets.Add
    Dim w As Workbook
    Set w = Workbooks.Add
    Set s = w.Worksheets(1)
    s.Range("A1").Name = "one": P 0
    s.Range("B1:C2").Name = "Two": P 0
    w.Names.Add "third", "=5*2": P 0
    w.Names.Add "fourth", "=" & s.Name & "!$A$9", False: P 0
    s.Range("K3").ListNames: P 0
    r = Empty: r = s.Range("K3").Value & "|" & Replace(s.Range("L3").Formula, s.Name, "Sheet") & "|" & Replace(s.Range("L3").Text, s.Name, "Sheet"): P r
    r = Empty: r = s.Range("K4").Value & "|" & Replace(s.Range("L4").Formula, s.Name, "Sheet"): P r
    r = Empty: r = s.Range("K5").Value & "|" & Replace(s.Range("L5").Formula, s.Name, "Sheet"): P r
    r = Empty: r = s.Range("K6").Value & "|" & Replace(s.Range("L6").Formula, s.Name, "Sheet"): P r
    r = Empty: r = s.Range("K7").Value: P r
    r = Empty: r = s.UsedRange.Address(0, 0): P r
    r = Empty: r = s.Range("L3").PrefixCharacter: P r
    r = Empty: r = s.Columns(11).ColumnWidth > 8.43 & s.Columns(12).ColumnWidth: P r
    s.Range("N1").Value = "first one": P 0
    s.Range("O1").Value = "2nd": P 0
    s.Range("P1").Value = "A1": P 0
    s.Range("Q1").Value = "one": P 0
    s.Range("M2").Value = "row a": P 0
    s.Range("M3").Value = "row b": P 0
    s.Range("M4").Value = 7: P 0
    s.Range("N2:Q4").Value = 1: P 0
    Application.DisplayAlerts = False
    r = Empty: r = s.Range("M1:Q4").CreateNames(True, True, False, False): P r
    Dim n As Name
    For Each n In w.Names
    P n.Name & " " & Replace(n.RefersTo, s.Name, "Sheet")
    Next
    r = Empty: r = s.Range("S1:T3").CreateNames(): P r
    s.Range("S1:T3").CreateNames: P 0
    s.Range("S1:T3").CreateNames False, False, True, False: P 0
    r = Empty: r = w.Names.Count: P r
    s.Range("U1").CreateNames True: P 0
    w.Close False: P 0
    Lists = Done()
End Function
