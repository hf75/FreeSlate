' Where cells lead and what is found: End, CurrentRegion, UsedRange, SpecialCells, Find, Replace, differences.
'== Questions
Option Explicit

Private Sub Fill1(ws As Worksheet)
    ' Some cells: B2:D5 filled but for C4, G2:G8 with a gap, a lonely one.
    ws.Range("B2:D5").Value = 1
    ws.Range("C4").ClearContents
    ws.Range("G2:G4").Value = 2
    ws.Range("G7:G8").Value = 3
    ws.Range("J10").Value = "x"
End Sub

Public Function Ends() As String
    Dim ws As Worksheet, v As Variant, d As Variant
    On Error Resume Next
    Set ws = Fresh: Fill1 ws
    For Each v In Array("A1", "B2", "B3", "D5", "C2", "C3", "C4", "C5", "G1", "G2", "G4", "G5", "G8", "J10", "A10", "B2:D5", "D5:B2", "G2,A1", "XFD1048576", "J1")
        For Each d In Array(xlUp, xlDown, xlToLeft, xlToRight)
            P v & " " & d & " " & ws.Range(v).End(d).Address: Er
        Next
    Next
    P ws.Cells(ws.Rows.Count, 7).End(xlUp).Row: Er
    P ws.Cells(ws.Rows.Count, "G").End(xlUp).Offset(1).Address: Er
    P ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column: Er
    P ws.Range("A65536").End(xlUp).Row: Er
    P ws.Range("B2", ws.Range("B2").End(xlDown)).Address: Er
    P ws.Range("B2", ws.Range("B2").End(xlToRight).End(xlDown)).Address: Er
    P ws.Range("B2").End(1).Address: Er
    P ws.Range("B2").End(2).Address: Er
    P ws.Range("B2").End(3).Address: Er
    P ws.Range("B2").End(4).Address: Er
    P ws.Range("B2").End(5).Address: Er
    P ws.Range("B2").End(-1).Address: Er
    ws.Rows("3:4").Hidden = True
    P ws.Range("B2").End(xlDown).Address: Er
    P ws.Range("G2").End(xlDown).Address: Er
    P ws.Range("G8").End(xlUp).Address: Er
    ws.Rows(8).Hidden = True
    P ws.Range("G7").End(xlDown).Address: Er
    P ws.Cells(ws.Rows.Count, 7).End(xlUp).Address: Er
    ws.Rows.Hidden = False
    ws.Range("L2").Formula = "=""""": ws.Range("L3").Value = 1: ws.Range("L4").Value = "'"
    P ws.Range("L1").End(xlDown).Address: Er
    P ws.Range("L9").End(xlUp).Address: Er
    ws.Range("N2:N4").Merge: ws.Range("N2").Value = 1: ws.Range("N5").Value = 2
    P ws.Range("N1").End(xlDown).Address: Er
    P ws.Range("N2").End(xlDown).Address: Er
    P ws.Range("N9").End(xlUp).Address: Er
    P ws.Range("N5").End(xlUp).Address: Er
    Ends = Done()
End Function

Public Function Regions() As String
    Dim ws As Worksheet, v As Variant
    On Error Resume Next
    Set ws = Fresh
    P ws.UsedRange.Address: Er
    P ws.Range("A1").CurrentRegion.Address: Er
    Fill1 ws
    P ws.UsedRange.Address: Er
    For Each v In Array("A1", "B2", "C4", "E5", "E6", "A6", "F1", "G5", "G6", "H9", "I9", "J10", "Z99", "B2:J10", "G2,B2")
        P v & " " & ws.Range(v).CurrentRegion.Address: Er
    Next
    ws.Range("M20").NumberFormat = "0.00"
    P ws.UsedRange.Address: Er
    ws.Range("M20").ClearFormats
    P ws.UsedRange.Address: Er
    ws.Range("M20").Value = 1: ws.Range("M20").ClearContents
    P ws.UsedRange.Address: Er
    ws.Rows(30).RowHeight = 33
    P ws.UsedRange.Address: Er
    ws.Columns(20).ColumnWidth = 33
    P ws.UsedRange.Address: Er
    P ws.UsedRange.Rows.Count: Er
    P ws.UsedRange.Rows(ws.UsedRange.Rows.Count).Row: Er
    P ws.UsedRange.SpecialCells(xlCellTypeLastCell).Address: Er
    P ws.Cells.SpecialCells(xlLastCell).Address: Er
    P ws.Range("A1").SpecialCells(xlLastCell).Row: Er
    Regions = Done()
End Function

Public Function Special() As String
    Dim ws As Worksheet, v As Variant, r As Range
    On Error Resume Next
    Set ws = Fresh
    P ws.Range("A1").SpecialCells(xlCellTypeConstants).Address: Er
    P ws.Range("A1:C3").SpecialCells(xlCellTypeBlanks).Address: Er
    P ws.Cells.SpecialCells(xlCellTypeLastCell).Address: Er
    ws.Range("A1").Value = 1: ws.Range("A2").Value = "x": ws.Range("A3").Value = True: ws.Range("A4").Value = CVErr(xlErrNA): ws.Range("A6").Value = 2
    ws.Range("C1").Formula = "=A1": ws.Range("C2").Formula = "=A2": ws.Range("C3").Formula = "=A3": ws.Range("C4").Formula = "=A4": ws.Range("C6").Formula = "=A6"
    ws.Range("B2:B3").Value = 5: ws.Range("E2").AddComment "note": ws.Range("E9").AddComment "note 2"
    For Each v In Array(xlCellTypeConstants, xlCellTypeFormulas, xlCellTypeBlanks, xlCellTypeComments, xlCellTypeLastCell, xlCellTypeVisible, xlCellTypeAllValidation, xlCellTypeSameValidation, xlCellTypeAllFormatConditions, xlCellTypeSameFormatConditions)
        P v & " all " & ws.Cells.SpecialCells(v).Address: Er
        P v & " A1:C6 " & ws.Range("A1:C6").SpecialCells(v).Address: Er
        P v & " A1 " & ws.Range("A1").SpecialCells(v).Address: Er
        P v & " A1:A6,C1:C3 " & ws.Range("A1:A6,C1:C3").SpecialCells(v).Address: Er
    Next
    For Each v In Array(xlNumbers, xlTextValues, xlLogical, xlErrors, xlNumbers + xlTextValues, xlLogical + xlErrors, 23, 0, 32)
        P v & " " & ws.Range("A1:C6").SpecialCells(xlCellTypeConstants, v).Address: Er
        P v & " " & ws.Range("A1:C6").SpecialCells(xlCellTypeFormulas, v).Address: Er
    Next
    P ws.Range("A1:C6").SpecialCells(99).Address: Er
    P ws.Range("A1:C6").SpecialCells(xlCellTypeConstants).Count: Er
    P ws.Range("A1:C6").SpecialCells(xlCellTypeConstants).Areas.Count: Er
    ws.Rows("2:3").Hidden = True
    P ws.Range("A1:C6").SpecialCells(xlCellTypeVisible).Address: Er
    P ws.Range("A2:C3").SpecialCells(xlCellTypeVisible).Address: Er
    ws.Columns("B").Hidden = True
    P ws.Range("A1:C6").SpecialCells(xlCellTypeVisible).Address: Er
    P ws.Range("A1").SpecialCells(xlCellTypeVisible).Address: Er
    ws.Rows.Hidden = False: ws.Columns.Hidden = False
    ws.Range("F1:F3").Validation.Add xlValidateWholeNumber, , xlBetween, 1, 5
    ws.Range("F5").Validation.Add xlValidateWholeNumber, , xlBetween, 1, 5
    ws.Range("F6").Validation.Add xlValidateWholeNumber, , xlBetween, 1, 6
    P ws.Cells.SpecialCells(xlCellTypeAllValidation).Address: Er
    P ws.Range("F1").SpecialCells(xlCellTypeSameValidation).Address: Er
    P ws.Range("F1:F6").SpecialCells(xlCellTypeSameValidation).Address: Er
    ws.Range("H1:H3").FormatConditions.Add xlCellValue, xlGreater, "=5"
    ws.Range("H5").FormatConditions.Add xlCellValue, xlGreater, "=5"
    P ws.Cells.SpecialCells(xlCellTypeAllFormatConditions).Address: Er
    P ws.Range("H1").SpecialCells(xlCellTypeSameFormatConditions).Address: Er
    ws.Range("A1:C6").SpecialCells(xlCellTypeBlanks).Value = "-"
    P Held(ws.Range("A1:C6")): Er
    ws.Range("A1:C6").SpecialCells(xlCellTypeConstants, xlNumbers).ClearContents
    P Held(ws.Range("A1:C6")): Er
    Special = Done()
End Function

Private Sub Fill2(ws As Worksheet)
    ws.Range("A1").Value = "Apple": ws.Range("B1").Value = "Pineapple": ws.Range("C1").Value = 5
    ws.Range("A2").Value = "pear": ws.Range("B2").Formula = "=""app""&""le""": ws.Range("C2").Formula = "=2+3"
    ws.Range("A3").Value = "apple*": ws.Range("B3").Value = 0.5: ws.Range("C3").Value = 15
    ws.Range("A4").Value = "a?b": ws.Range("B4").Value = #1/2/2003#: ws.Range("C4").Value = True
    ws.Range("A5").Value = "~x": ws.Range("B5").Value = "apple": ws.Range("C5").Formula = "=NA()"
    ws.Range("B3").NumberFormat = "0%"
    ws.Range("E1").AddComment "an apple"
End Sub

Public Function Finds() As String
    Dim ws As Worksheet, r As Range, c As Range, first As String, s As String, i As Long
    On Error Resume Next
    Set ws = Fresh: Fill2 ws: Set r = ws.Range("A1:C5")
    P At(r.Find("apple", LookIn:=xlValues, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False)): Er
    P At(r.Find("apple", ws.Range("C5"))): Er
    P At(r.Find("apple", ws.Range("A1"))): Er
    P At(r.Find("apple", ws.Range("B1"))): Er
    P At(r.Find("apple", LookIn:=xlFormulas)): Er
    P At(r.Find("apple", ws.Range("B1"), LookIn:=xlFormulas)): Er
    P At(r.Find("apple", LookAt:=xlWhole, LookIn:=xlValues)): Er
    P At(r.Find("apple")): Er
    P At(r.Find("APPLE", MatchCase:=True)): Er
    P At(r.Find("Apple", MatchCase:=True)): Er
    P At(r.Find("apple", LookAt:=xlPart, MatchCase:=False)): Er
    P At(r.Find("apple", SearchDirection:=xlPrevious)): Er
    P At(r.Find("apple", SearchOrder:=xlByColumns)): Er
    P At(r.Find("apple", After:=ws.Range("A3"), SearchOrder:=xlByColumns)): Er
    P At(r.Find("apple", SearchOrder:=xlByRows)): Er
    P At(r.Find(5, LookAt:=xlWhole)): Er
    P At(r.Find(5, LookAt:=xlPart)): Er
    P At(r.Find(5, LookIn:=xlFormulas, LookAt:=xlWhole)): Er
    P At(r.Find("5", LookIn:=xlFormulas, LookAt:=xlPart)): Er
    P At(r.Find(0.5, LookIn:=xlValues, LookAt:=xlWhole)): Er
    P At(r.Find("50%", LookIn:=xlValues, LookAt:=xlWhole)): Er
    P At(r.Find("0.5", LookIn:=xlFormulas, LookAt:=xlWhole)): Er
    P At(r.Find("0,5", LookIn:=xlFormulas, LookAt:=xlWhole)): Er
    P At(r.Find(#1/2/2003#, LookIn:=xlValues, LookAt:=xlWhole)): Er
    P At(r.Find(#1/2/2003#, LookIn:=xlFormulas, LookAt:=xlWhole)): Er
    P At(r.Find("1/2/2003", LookIn:=xlFormulas, LookAt:=xlWhole)): Er
    P At(r.Find("02.01.2003", LookIn:=xlValues, LookAt:=xlWhole)): Er
    P At(r.Find(True, LookIn:=xlValues, LookAt:=xlWhole)): Er
    P At(r.Find("TRUE", LookIn:=xlValues, LookAt:=xlWhole)): Er
    P At(r.Find("WAHR", LookIn:=xlValues, LookAt:=xlWhole)): Er
    P At(r.Find("#N/A", LookIn:=xlValues, LookAt:=xlWhole)): Er
    P At(r.Find("#NV", LookIn:=xlValues, LookAt:=xlWhole)): Er
    P At(r.Find("=NA()", LookIn:=xlFormulas, LookAt:=xlWhole)): Er
    P At(r.Find("=NV()", LookIn:=xlFormulas, LookAt:=xlWhole)): Er
    P At(r.Find("=2+3", LookIn:=xlFormulas, LookAt:=xlPart)): Er
    P At(r.Find("ap*", LookIn:=xlValues, LookAt:=xlWhole)): Er
    P At(r.Find("ap*", LookAt:=xlWhole, After:=ws.Range("A1"))): Er
    P At(r.Find("apple~*", LookAt:=xlWhole)): Er
    P At(r.Find("a?b", LookAt:=xlWhole)): Er
    P At(r.Find("p?a", LookAt:=xlPart)): Er
    P At(r.Find("~~x", LookAt:=xlWhole)): Er
    P At(r.Find("~x", LookAt:=xlWhole)): Er
    P At(r.Find("*", LookAt:=xlPart)): Er
    P At(ws.Cells.Find("*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious)): Er
    P At(ws.Cells.Find("*", ws.Range("A1"), xlFormulas, , xlByColumns, xlPrevious)): Er
    P At(ws.Cells.Find(What:="*", After:=ws.Range("A1"), LookIn:=xlValues, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)): Er
    P At(ws.Cells.Find("", LookAt:=xlWhole)): Er
    P At(r.Find("", LookAt:=xlWhole)): Er
    P At(ws.Range("A1:C7").Find("", LookAt:=xlWhole)): Er
    P At(r.Find("nothing here")): Er
    P r.Find("nothing here") Is Nothing: Er
    P At(ws.Cells.Find("apple", LookIn:=xlComments, LookAt:=xlPart)): Er
    P At(r.Find("apple", LookIn:=xlComments)): Er
    P At(r.Find("apple", After:=ws.Range("Z9"), LookIn:=xlValues)): Er
    P At(r.Find("apple", After:=ws.Range("A1:B2"))): Er
    P At(ws.Range("B1").Find("apple")): Er
    P At(ws.Range("A2").Find("apple")): Er
    P At(ws.Range("A2:A3,B5").Find("apple")): Er
    P At(ws.Range("A:A").Find("apple")): Er
    P At(ws.Rows(5).Find("apple")): Er
    P At(r.Find("apple", LookIn:=99)): Er
    P At(r.Find("apple", LookAt:=99)): Er
    ' As every program does it.
    Set c = r.Find("apple", LookIn:=xlValues, LookAt:=xlPart, SearchOrder:=xlByRows)
    If Not c Is Nothing Then
        first = c.Address
        Do
            s = s & At(c) & " ": i = i + 1
            Set c = r.FindNext(c)
        Loop While Not c Is Nothing And c.Address <> first And i < 20
    End If
    P s: Er: s = "": i = 0
    Set c = r.Find("apple", SearchDirection:=xlPrevious): first = c.Address
    Do
        s = s & At(c) & " ": i = i + 1
        Set c = r.FindPrevious(c)
    Loop While c.Address <> first And i < 20
    P s: Er
    P At(r.FindNext): Er
    P At(r.FindPrevious): Er
    P At(ws.Range("A1:A5").FindNext(ws.Range("A1"))): Er
    P At(r.FindNext(ws.Range("B2"))): Er
    r.Find "pear", LookAt:=xlWhole
    P At(r.FindNext(ws.Range("A1"))): Er
    Finds = Done()
End Function

' What of a search stays for the next one, and by Replace.
Public Function Find_Remembers() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh: Fill2 ws: Set r = ws.Range("A1:C5")
    P At(r.Find("ple", ws.Range("A1"), xlValues, xlWhole, xlByRows, xlNext, False)): Er
    P At(r.Find("ple")): Er
    P At(r.Find("ple", LookAt:=xlPart)): Er
    P At(r.Find("ple")): Er
    r.Replace "zzz", "yyy", LookAt:=xlWhole
    P At(r.Find("ple")): Er
    r.Replace "zzz", "yyy", LookAt:=xlPart, SearchOrder:=xlByColumns, MatchCase:=True
    P At(r.Find("ple")): Er
    P At(r.Find("PLE")): Er
    P At(r.Find("PLE", MatchCase:=False)): Er
    P At(r.Find("PLE")): Er
    P At(r.Find("5", LookIn:=xlFormulas)): Er
    P At(r.Find("3")): Er
    P At(r.Find("3", LookIn:=xlValues)): Er
    P At(r.Find("3")): Er
    P At(r.Find("ple", MatchCase:=True)): Er
    P At(r.Find("APP")): Er
    r.Find "ple", SearchOrder:=xlByRows, LookAt:=xlPart, LookIn:=xlFormulas, MatchCase:=False
    Find_Remembers = Done()
End Function

Public Function Replaces() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh: Fill2 ws: Set r = ws.Range("A1:C5")
    P r.Replace("apple", "plum", xlPart, xlByRows, False): Er
    P Held(r): Er
    P r.Replace("nothing", "plum"): Er
    P r.Replace("5", "6", xlPart): Er
    P Held(r): Er
    P r.Replace("PLUM", "nut", xlPart, , True): Er
    P r.Replace("PLUM", "nut", xlWhole, , False): Er
    P Held(r): Er
    ws.Cells.Clear: Fill2 ws
    P r.Replace("5", "1/2/2003", xlWhole): Er
    P Held(r): Er: P ws.Range("C1").NumberFormat: Er
    ws.Cells.Clear: ws.Range("A1").Value = "a1b": ws.Range("A2").Value = "a5"
    P ws.Range("A1:A2").Replace("a", "", xlPart): Er
    P Held(ws.Range("A1:A2")): Er
    ws.Range("A1").Value = "x=1+2": ws.Range("A1").Replace "x", "", xlPart
    P Held(ws.Range("A1:A2")): Er
    ws.Range("A1").Value = "a*b*c": ws.Range("A1").Replace "~*", "-", xlPart
    P Held(ws.Range("A1:A2")): Er
    ws.Range("A1").Value = "one two three": ws.Range("A1").Replace " *", "", xlPart
    P Held(ws.Range("A1:A2")): Er
    ws.Range("A1:A2").Value = "": ws.Range("A1:A2").Replace "", "new", xlWhole
    P Held(ws.Range("A1:B3")): Er
    ws.Range("A1").Value = 5: ws.Range("A2").Formula = "=A1*2": ws.Range("A1").Replace 5, 7
    P Held(ws.Range("A1:A2")): Er
    ws.Range("A1:A2").Replace "=", "#", xlPart
    P Held(ws.Range("A1:A2")): Er
    ws.Range("A1:A2").Replace "#", "=", xlPart
    P Held(ws.Range("A1:A2")): Er
    ws.Range("A2").Replace "*2", "*(2", xlPart
    P Held(ws.Range("A1:A2")): Er
    ws.Range("A1").Value = "'5": ws.Range("A1").Replace "5", "6"
    P Held(ws.Range("A1:A2")): Er: P ws.Range("A1").PrefixCharacter: Er
    ws.Range("A1").Value = "a" & vbLf & "b": ws.Range("A1").Replace vbLf, " "
    P Held(ws.Range("A1:A2")): Er
    ws.Range("C1:D2").Value = "q": ws.Range("C1").Replace "q", "r"
    P Held(ws.Range("C1:D2")): Er
    ws.Protect: P ws.Range("C1:D2").Replace("q", "s"): Er: P Held(ws.Range("C1:D2")): Er: ws.Unprotect
    Replaces = Done()
End Function

' Searching by formats.
Public Function Find_Formats() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh: Fill2 ws: Set r = ws.Range("A1:C5")
    ws.Range("B3").Font.Bold = True: ws.Range("B5").Font.Bold = True: ws.Range("C1").Interior.Color = vbYellow
    Application.FindFormat.Clear
    Application.FindFormat.Font.Bold = True
    P Application.FindFormat.Font.Bold: Er
    P Application.FindFormat.Font.Italic: Er
    P At(r.Find("", SearchFormat:=True)): Er
    P At(r.Find("*", LookAt:=xlPart, SearchFormat:=True)): Er
    P At(r.Find("apple", SearchFormat:=True)): Er
    P At(r.Find("apple", SearchFormat:=False)): Er
    P At(r.FindNext(ws.Range("B3"))): Er
    Application.FindFormat.Clear
    P Application.FindFormat.Font.Bold: Er
    Application.FindFormat.Interior.Color = vbYellow
    P At(r.Find("", SearchFormat:=True)): Er
    Application.ReplaceFormat.Clear
    Application.ReplaceFormat.Font.Italic = True
    Application.ReplaceFormat.Interior.Color = vbRed
    r.Replace "", "", SearchFormat:=True, ReplaceFormat:=True
    P ws.Range("C1").Font.Italic: Er: P ws.Range("C1").Interior.Color: Er: P ws.Range("C1").Value: Er
    r.Replace "apple", "nut", xlPart, SearchFormat:=False, ReplaceFormat:=True
    P Held(r): Er: P ws.Range("B1").Font.Italic: Er: P ws.Range("A2").Font.Italic: Er
    Application.FindFormat.Clear: Application.ReplaceFormat.Clear
    P TypeName(Application.FindFormat): Er
    Find_Formats = Done()
End Function

Public Function Differences() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("A1:C4")
    r.Value = 1: ws.Range("B2").Value = 2: ws.Range("C4").Value = 3: ws.Range("A3").Value = 4
    P r.ColumnDifferences(ws.Range("A1")).Address: Er
    P r.ColumnDifferences(ws.Range("B2")).Address: Er
    P r.RowDifferences(ws.Range("A1")).Address: Er
    P r.RowDifferences(ws.Range("B1")).Address: Er
    P r.RowDifferences(ws.Range("Z1")).Address: Er
    P ws.Range("A1:A2").ColumnDifferences(ws.Range("A1")).Address: Er
    Differences = Done()
End Function
