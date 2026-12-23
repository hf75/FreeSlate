' Lists a third time: what makes Range.Sort forget, lists of words by number, texts to columns in the less usual ways, outlines made of formulas, their styles,
' icons of the sets, and what procedures are told of filters that copy.
'== Questions
Option Explicit

Private Sub People(ws As Worksheet)
    ws.Range("A1:D1").Value = Array("Name", "Town", "Age", "Paid")
    ws.Range("A2:D2").Value = Array("Dora", "Ulm", 31, 12.5)
    ws.Range("A3:D3").Value = Array("adam", "Kiel", 45, 7)
    ws.Range("A4:D4").Value = Array("Carl", "Ulm", 28, 12.5)
    ws.Range("A5:D5").Value = Array("Bea", "Bonn", 45, 99)
    ws.Range("A6:D6").Value = Array("Adam", "Ulm", 9, 0)
End Sub

Private Function Names(r As Range) As String
    Dim c As Range
    For Each c In r.Columns(1).Cells
        Names = Names & IIf(Len(Names) > 0, " ", "") & IIf(IsError(c.Value), "err", CStr(c.Text))
    Next
End Function

Private Function First(ws As Worksheet) As String
    First = Names(ws.Range("A1:A6"))
End Function

' People sorted by their names, the last first, with headers.
Private Sub Down(ws As Worksheet)
    ws.Range("A1:D6").Clear
    People ws
    ws.Range("A1:D6").Sort Key1:=ws.Range("A1"), Order1:=xlDescending, Header:=xlYes
End Sub

Public Function Forgotten() As String
    Dim ws As Worksheet, f As SortField
    On Error Resume Next
    Set ws = Fresh
    Down ws: ws.Range("A1:D6").Sort Key1:=ws.Range("C1"): P First(ws): Er
    Down ws: ws.Sort.SortFields.Clear: ws.Range("A1:D6").Sort Key1:=ws.Range("C1"): P First(ws): Er
    Down ws: ws.Sort.SortFields.Add ws.Range("B1"): ws.Range("A1:D6").Sort Key1:=ws.Range("C1"): P First(ws): Er
    Down ws: ws.Sort.Apply: ws.Range("A1:D6").Sort Key1:=ws.Range("C1"): P First(ws): Er
    Down ws: ws.Sort.Header = xlNo: ws.Range("A1:D6").Sort Key1:=ws.Range("C1"): P First(ws): Er
    Down ws: ws.Sort.SortFields(1).Order = xlAscending: ws.Range("A1:D6").Sort Key1:=ws.Range("C1"): P First(ws): Er
    Down ws: ws.Sort.SortFields(1).Delete: ws.Range("A1:D6").Sort Key1:=ws.Range("C1"): P First(ws): Er
    Down ws: ws.Sort.SetRange ws.Range("A1:B3"): ws.Range("A1:D6").Sort Key1:=ws.Range("C1"): P First(ws): Er
    Down ws: ws.Range("A1:D6").AutoFilter: ws.Range("A1:D6").Sort Key1:=ws.Range("C1"): P First(ws): Er: ws.AutoFilterMode = False
    Down ws: ws.Range("K1:K2").Sort Key1:=ws.Range("K1"), Order1:=xlAscending, Header:=xlNo: ws.Range("A1:D6").Sort Key1:=ws.Range("C1"): P First(ws): Er
    Down ws: ws.Range("K1:K2").Value = 1: ws.Range("K1:K2").Sort Key1:=ws.Range("K1"), Order1:=xlAscending, Header:=xlNo: ws.Range("A1:D6").Sort Key1:=ws.Range("C1"): P First(ws): Er
    Down ws: ws.Range("A1:D6").Sort Key1:=ws.Range("Z1"), Order1:=xlAscending, Header:=xlNo: Note: ws.Range("A1:D6").Sort Key1:=ws.Range("C1"): P First(ws): Er
    ws.Range("A1:D6").Sort Key1:=ws.Range("A1"), Order1:=xlAscending, Key2:=ws.Range("B1"), Order2:=xlDescending, Header:=xlYes
    ws.Range("A1:D6").Sort Key1:=ws.Range("B1"), Key2:=ws.Range("C1"): P Held(ws.Range("A1:D6")): Er
    ws.Range("A1:A8").Value = Application.Transpose(Array("Sonntag", "Feb", "Mo", "Dienstag", "Januar", "x", "So", "Di"))
    ws.Range("A1:A8").Sort Key1:=ws.Range("A1"), Order1:=xlAscending, Header:=xlNo, OrderCustom:=6: P Names(ws.Range("A1:A8")): Er: P CLng(ws.Sort.SortFields(1).CustomOrder): Er
    ws.Range("A1:A8").Sort Key1:=ws.Range("A1"): P Names(ws.Range("A1:A8")): Er
    ws.Sort.SortFields.Clear: Set f = ws.Sort.SortFields.Add(ws.Range("A1"), , , 5): P CLng(f.CustomOrder): Er: ws.Sort.SetRange ws.Range("A1:A8"): ws.Sort.Header = xlNo: ws.Sort.Apply: Note: P Names(ws.Range("A1:A8")): Er
    f.CustomOrder = 6: P CLng(f.CustomOrder): Er: ws.Sort.Apply: Note: P Names(ws.Range("A1:A8")): Er
    f.CustomOrder = 0: Note: P f.CustomOrder: Er: f.CustomOrder = 1: Note: P f.CustomOrder: Er: f.CustomOrder = 9: Note: P f.CustomOrder: Er: f.CustomOrder = 10: Note: P f.CustomOrder: Er
    ws.Range("A1:A8").Sort Key1:=ws.Range("A1:A8"), Header:=xlNo: P ws.Sort.SortFields(1).Key.Address: Er: ws.Range("A1:B8").Sort Key1:=ws.Range("B2:B5"), Header:=xlNo: P ws.Sort.SortFields(1).Key.Address: Er
    ws.Range("A1:B8").Sort Key1:=ws.Columns(2), Header:=xlNo: P ws.Sort.SortFields(1).Key.Address: Er
    Forgotten = Done()
End Function

Public Function Splits() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = "ab  cd e": ws.Range("A2").Value = "x   yz f": ws.Range("A1:A2").TextToColumns ws.Range("C1"), xlFixedWidth: Note: P Held(ws.Range("C1:G2")): Er
    ws.Range("C1:G2").ClearContents: ws.Range("A1:A2").Parse , ws.Range("C1"): Note: P Held(ws.Range("C1:G2")): Er
    ws.Range("C1:G2").ClearContents: ws.Range("A1:A2").Parse "[ab] [cd e]", ws.Range("C1"): Note: P Held(ws.Range("C1:G2")): Er
    ws.Range("C1:G2").ClearContents: ws.Range("A1:A2").Parse "ab[  c]d[ ]e", ws.Range("C1"): Note: P Held(ws.Range("C1:G2")): Er
    ws.Range("C1:G2").ClearContents: ws.Range("A1:A2").Parse "abc", ws.Range("C1"): Note: P Held(ws.Range("C1:G2")): Er
    ws.Range("A1").Value = "a" & vbLf & "b,c": ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, Comma:=True: Note: P Held(ws.Range("C1:E1")): Er
    ws.Range("C1:G2").ClearContents: ws.Range("A1").Value = "1xy2x3": ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, Other:=True, OtherChar:="xy": Note: P Held(ws.Range("C1:G1")): Er
    ws.Range("C1:G2").ClearContents: ws.Range("A1").Value = "'a,b',c": ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, xlTextQualifierSingleQuote, Comma:=True: Note: P Held(ws.Range("C1:G1")): Er
    ws.Range("C1:G2").ClearContents: ws.Range("A1").Value = """a,b"",c": ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, xlTextQualifierNone, Comma:=True: Note: P Held(ws.Range("C1:G1")): Er
    ws.Range("C1:G2").ClearContents: ws.Range("A1").Value = "'1,2": ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, Comma:=True, FieldInfo:=Array(1, 2): Note: P Held(ws.Range("C1:G1")): Er
    ws.Range("C1:G2").Clear: ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, Comma:=True, FieldInfo:=Array(Array(2, 2)): Note: P Held(ws.Range("C1:G1")): Er
    ws.Range("C1:G2").Clear: ws.Range("A1").TextToColumns ws.Range("C1"), 5, Comma:=True: Note: P Held(ws.Range("C1:G1")): Er
    ws.Range("C1:G2").Clear: ws.Range("A1").TextToColumns ThisWorkbook.Worksheets("Sheet1").Range("C1"), xlDelimited, Comma:=True: Note: P Held(ws.Range("C1:G1")): Er
    ws.Range("C1:G2").Clear: ws.Range("A1").TextToColumns ws.Range("C1:D5"), xlDelimited, Comma:=True: Note: P Held(ws.Range("C1:G1")): Er
    ws.Range("C1:G2").Clear: ws.Range("A1").TextToColumns ws.Range("C1"): Note: P Held(ws.Range("C1:G1")): Er
    ws.Range("C1:G2").Clear: ws.Range("A1").Value = "a,,b": ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, ConsecutiveDelimiter:=True, Comma:=True: Note: P Held(ws.Range("C1:G1")): Er
    ws.Range("C1:G2").Clear: ws.Range("A1").Value = 1.5: ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, Comma:=True: Note: P Held(ws.Range("C1:G1")): Er
    ws.Range("A1,A3").TextToColumns ws.Range("C1"), xlDelimited, Comma:=True: Note
    Splits = Done()
End Function

' The levels Excel gives rows and columns by itself, and where it takes the totals to stand; then the sheet begins anew.
Private Sub A(ws As Worksheet, Optional area As String = "A1")
    Dim i As Long, t As String
    On Error Resume Next
    ws.Range(area).AutoOutline
    Note
    For i = 1 To 12: t = t & ws.Rows(i).OutlineLevel: Next
    t = t & " "
    For i = 1 To 10: t = t & ws.Columns(i).OutlineLevel: Next
    P t & " " & ws.Outline.SummaryRow & " " & ws.Outline.SummaryColumn: Er
    ws.Cells.ClearOutline
    ws.Outline.SummaryRow = xlSummaryBelow
    ws.Outline.SummaryColumn = xlSummaryOnRight
    ws.Cells.Clear
    ws.Range("A1:C5").Value = 2
    Err.Clear
End Sub

Public Function Outlined() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C5").Value = 2
    ws.Range("A6").Formula = "=SUM(A1:A5)+SUM(C1:C5)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)+SUM(B1:B5)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A3,A4:A5)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A3)+SUM(A4:A5)": A ws
    ws.Range("A6").Formula = "=SUM(A4:A5)+SUM(A1:A3)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)+SUM(A1:A3)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A3)+SUM(A1:A5)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A3)+SUM(B4:B5)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A3)+SUM(A5:A5)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)-C5": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)-A5": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)/C6": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)+Sheet1!A1": A ws
    ws.Range("A6").Formula = "=Sheet1!A1+SUM(A1:A5)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)+D8": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)+A9": A ws
    ws.Range("A6").Formula = "=SUM(Data!A1:A5)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)": ws.Range("A7").Formula = "=AVERAGE(A1:A5)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)": ws.Range("B7").Formula = "=AVERAGE(B1:B5)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)": ws.Range("A7").Formula = "=A6*0.19": ws.Range("A8").Formula = "=A6+A7": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)": ws.Range("A7").Formula = "=A6*0.19": A ws
    ws.Range("A6").Formula = "=SUM(A1:A3)": ws.Range("A7").Formula = "=SUM(A1:A5)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)": ws.Range("A7").Formula = "=SUM(A1:A6)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)": ws.Range("A8").Formula = "=SUM(A1:A5)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)": ws.Range("A12").Formula = "=SUM(A1:A11)": A ws
    ws.Range("A3").Formula = "=A1+A2": A ws
    ws.Range("A4").Formula = "=A1+A3": A ws
    ws.Range("A6").Formula = "=A2+A3+A4": A ws
    ws.Range("A6").Formula = "=A1+A2": A ws
    ws.Range("A6").Formula = "=A1*A2-A3": A ws
    ws.Range("A6").Formula = "=A3+A2+A1": A ws
    ws.Range("B2").Formula = "=SUM(A1:A5)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)": ws.Range("B6").Formula = "=SUM(B7:B9)": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)": ws.Range("C3").Formula = "=SUM(A3:B3)": A ws
    ws.Range("A1").Formula = "=SUM(B1:C1)": ws.Range("F1").Formula = "=SUM(D1:E1)": A ws
    ws.Range("D1").Formula = "=SUM(A1:C1)": ws.Range("E1").Formula = "=AVERAGE(A1:C1)": A ws
    ws.Range("D1").Formula = "=SUM(A1:C1)": ws.Range("E2").Formula = "=AVERAGE(A2:C2)": A ws
    ws.Range("A6").Formula = "=INDEX(A1:A5,2)": A ws
    ws.Range("A6").Formula = "=VLOOKUP(1,A1:C5,2)": A ws
    ws.Range("F6").Formula = "=SUM(A1:C5)": A ws
    ws.Range("A6").Formula = "=A1:A5": A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)": ws.Rows("1:3").Group: A ws
    ws.Range("A6").Formula = "=SUM(A1:A5)": ws.Rows("1:3").Hidden = True: A ws
    ws.Rows.Hidden = False
    ws.Range("A3").Formula = "=SUM(A1:A2)": ws.Range("A6").Formula = "=SUM(A4:A5)": ws.Range("A7").Formula = "=SUM(A3,A6)": A ws
    ws.Range("A3").Formula = "=SUM(A1:A2)": ws.Range("A7").Formula = "=SUM(A5:A6)": ws.Range("A8").Formula = "=A3+A7": A ws
    ws.Range("A3").Formula = "=SUM(A1:A2)": ws.Range("B6").Formula = "=SUM(B4:B5)": ws.Range("A7").Formula = "=A3+B6": A ws
    Outlined = Done()
End Function

Public Function Styled() As String
    Dim ws As Worksheet, i As Long, t As String
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C5").Value = 2: ws.Range("A6:C6").Formula = "=SUM(A1:A5)": ws.Range("D1:D6").Formula = "=SUM(A1:C1)": ws.Range("A7").Formula = "=SUM(A1:A6)": ws.Range("A1").AutoOutline: Note
    P ws.Range("A1").ApplyOutlineStyles: Er: P ws.Range("A6").Style.Name: Er: P ws.Range("A7").Style.Name: Er: P ws.Range("D1").Style.Name: Er: P ws.Range("D6").Style.Name: Er: P ws.Range("A1").Style.Name: Er
    P ws.Range("H6").Style.Name: Er: P ws.Range("A7").Font.Bold: Er: P ws.Range("A7").Font.Italic: Er: P ws.Range("A6").Font.Bold: Er: P ws.Range("A6").Font.Italic: Er: P ws.Range("D1").Font.Bold: Er
    P ws.Cells.ApplyOutlineStyles: Er: P ws.Range("A7").Style.Name: Er: P ThisWorkbook.Styles.Count: Er
    P ws.Rows(10).ShowDetail: Er: ws.Rows(10).ShowDetail = False: Note: P ws.Rows("5:6").ShowDetail: Er: ws.Rows("5:6").ShowDetail = False: Note
    For i = 1 To 8: t = t & IIf(ws.Rows(i).Hidden, "-", "x"): Next
    P t: Er: P ws.Range("A7").ShowDetail: Er: ws.Range("A7").ShowDetail = False: Note: P ws.Columns(4).ShowDetail: Er: P ws.Columns("A:C").OutlineLevel: Er: P ws.Columns("A:D").OutlineLevel: Er: P ws.Range("A2:B3").Ungroup: Er
    P ws.Rows("4:9").Ungroup: Er: t = "": For i = 1 To 8: t = t & ws.Rows(i).OutlineLevel: Next: P t: Er: P ws.Rows("1:8").Summary: Er: P ws.Range("A1").Summary: Er: P ws.Columns(4).Summary: Er: P ws.Rows(20).Summary: Er
    For i = 1 To 9: ws.Rows(20).Group: Next: Note: P ws.Rows(20).OutlineLevel: Er: ws.Rows("20:21").OutlineLevel = 2: Note: P ws.Rows("20:21").OutlineLevel: Er
    Styled = Done()
End Function

Public Function Icons_Of_Sets() As String
    Dim ws As Worksheet, i As Long, j As Long, c As IconSetCondition, t As String
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:A9").Value = 1
    For i = 1 To 20
        ws.Cells.FormatConditions.Delete
        Set c = ws.Range("A1:A9").FormatConditions.AddIconSetCondition
        c.IconSet = ThisWorkbook.IconSets(i)
        t = i & ": " & c.IconSet.ID & " " & c.IconSet.Count & " " & c.IconCriteria.Count & " ["
        For j = 1 To c.IconCriteria.Count
            t = t & c.IconCriteria(j).Icon & "/" & c.IconCriteria(j).Value & "/" & c.IconCriteria(j).Type & "/" & c.IconCriteria(j).Operator & " "
        Next
        P t & "]": Er
    Next
    P ThisWorkbook.IconSets(1)(2).Index: Er: P ThisWorkbook.IconSets(1).Item(3).Index: Er: P ThisWorkbook.IconSets(21).ID: Er: P ThisWorkbook.IconSets(0).ID: Er: P TypeName(ThisWorkbook.IconSets(1).Parent): Er: P TypeName(ThisWorkbook.IconSets(1)(1).Parent): Er
    P ThisWorkbook.IconSets(1)(4).Index: Er: P ThisWorkbook.IconSets("3Arrows").ID: Er: P TypeName(ThisWorkbook.IconSets.Parent): Er
    Icons_Of_Sets = Done()
End Function
