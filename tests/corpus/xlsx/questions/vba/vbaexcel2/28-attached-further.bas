' What lies on cells, further: groups made of cells, subtotals and checks once more, tables whose cells are shifted, notes on merged cells, links over parts
' of ranges, rules given in odd ways, their looks and scales, groups of sparklines.
'== Questions
Option Explicit

Private Function Levels(ws As Worksheet) As String
    Dim i As Long
    For i = 1 To 9: Levels = Levels & ws.Rows(i).OutlineLevel: Next
    Levels = Levels & " "
    For i = 1 To 6: Levels = Levels & ws.Columns(i).OutlineLevel: Next
End Function

Private Function Shut(ws As Worksheet) As String
    Dim i As Long
    For i = 1 To 9: Shut = Shut & IIf(ws.Rows(i).Hidden, "-", "x"): Next
    Shut = Shut & " "
    For i = 1 To 6: Shut = Shut & IIf(ws.Columns(i).Hidden, "-", "x"): Next
End Function

' Which cells a rule fills.
Private Function Seen(r As Range) As String
    Dim c As Range
    For Each c In r.Cells
        Seen = Seen & IIf(c.DisplayFormat.Interior.ColorIndex = xlColorIndexNone, ".", "x")
    Next
End Function

Public Function Groups_By_Shape() As String
    Dim ws As Worksheet, v As Variant
    On Error Resume Next
    Set ws = Fresh
    For Each v In Array("B3", "B3:C3", "B3:B4", "B3:C4", "B3:C5", "B3:D4", "B3:D3,B5", "3:3", "B:B")
        ws.Cells.ClearOutline
        Ps v, ws.Range(v).Group: Er: P Levels(ws): Er: P ws.Range(v).Ungroup: Er: P Levels(ws): Er
    Next
    ws.Cells.ClearOutline: ws.Rows("2:6").Group: ws.Rows("3:4").Group: ws.Columns("B:D").Group: P Levels(ws): Er
    P ws.Range("B3:B5").Ungroup: Er: P Levels(ws): Er: P ws.Range("C3:D4").Ungroup: Er: P Levels(ws): Er
    ws.Cells.ClearOutline: ws.Rows("2:6").Group: ws.Rows("3:4").Group: ws.Columns("B:D").Group: ws.Rows(7).ShowDetail = False: ws.Columns(5).ShowDetail = False: P Shut(ws): Er
    P ws.Range("A3:B4").ClearOutline: Er: P Levels(ws): Er: P Shut(ws): Er
    P ws.Rows("5:5").ClearOutline: Er: P Levels(ws): Er: P Shut(ws): Er
    P ws.Range("H20").ClearOutline: Er: P Levels(ws): Er: P Shut(ws): Er
    ws.Rows.Hidden = False: ws.Columns.Hidden = False
    ws.Rows("2:6").Group: ws.Rows(7).ShowDetail = False: P ws.Cells.ClearOutline: Er: P Shut(ws): Er
    ws.Rows.Hidden = False
    ws.Rows("2:6").Group: ws.Rows("4:5").Hidden = True: P ws.Rows("1:9").ClearOutline: Er: P Shut(ws): Er
    ws.Rows.Hidden = False
    ws.Rows("2:6").Group: ws.Columns("B:C").Group
    For Each v In Array(1, 2, -1, 0, 8, 9, "2", Empty)
        Ps v, ws.Outline.ShowLevels(v): Er: P Shut(ws): Er
    Next
    ws.Outline.ShowLevels , 1: Note: P Shut(ws): Er: ws.Outline.ShowLevels , 9: Note: ws.Outline.ShowLevels 9, 2: Note: P Shut(ws): Er
    Groups_By_Shape = Done()
End Function

Public Function Totals_Again() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C4").Value = [{"Town","Kind","Sum";"Bonn","a",1;"Bonn","b",2;"Kiel","a",3}]
    P ws.Range("A1:C4").Subtotal(1, xlSum, Array(3), True, False, xlSummaryAbove): Er: P ws.Outline.SummaryRow: Er
    P ws.Range("A1").RemoveSubtotal: Er: P ws.Outline.SummaryRow: Er: P Held(ws.Range("A1:C5")): Er
    P ws.Range("A1:C4").Subtotal(1, xlSum, Array(3)): Er: P Held(ws.Range("A1:C8")): Er: P ws.Outline.SummaryRow: Er
    ws.Range("A1").RemoveSubtotal: ws.Outline.SummaryRow = xlSummaryBelow
    P ws.Range("A1:C4").Subtotal(1, xlSum, Array(3)): Er: P Held(ws.Range("A1:C8")): Er
    ws.Range("A1").RemoveSubtotal: P ws.Range("A1").RemoveSubtotal: Er
    P ws.Range("A1:C4").Subtotal(1, 0, Array(3)): Er: P ws.Range("A1:C4").Subtotal(0, xlSum, Array(3)): Er: P ws.Range("A1:C4").Subtotal(1, xlSum, Array(4)): Er: P ws.Range("A1:C4").Subtotal(1, xlSum, Array()): Er
    P Held(ws.Range("A1:C5")): Er
    P ws.Range("A1:C4").Subtotal(1, xlSum, Array(1, 3)): Er: P Held(ws.Range("A1:C8")): Er
    ws.Range("A1").RemoveSubtotal
    P ws.Range("H1").Subtotal(1, xlSum, Array(1)): Er: P ws.Range("H1").RemoveSubtotal: Er
    ws.Range("K1").Value = "x": P ws.Range("K1").Subtotal(1, xlSum, Array(1)): Er: ws.Range("K2").Value = 1: P ws.Range("K1:K2").Subtotal(1, xlSum, Array(1)): Er: P Held(ws.Range("K1:K5")): Er
    Totals_Again = Done()
End Function

Public Function Marks_Again() As String
    Dim ws As Worksheet, i As Long
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:A2").Value = "'5"
    For i = 9 To 20: Ps i, ws.Range("A1").Errors(i).Value: Er: Next
    P ws.Range("A1").Errors(-1).Value: Er: P ws.Range("A1").Errors("3").Value: Er: P ws.Range("A1").Errors.Item(3).Value: Er: P TypeName(ws.Range("A1").Errors.Parent): Er: P TypeName(ws.Range("A1").Errors(3).Parent): Er
    P TypeName(ws.Range("A1:A2").Errors): Er: P TypeName(ws.Range("A1:A2").Errors(3)): Er: P ws.Range("A1:A2").Errors(3).Ignore: Er: ws.Range("A1:A2").Errors(3).Ignore = True: Note: P ws.Range("A1").Errors(3).Ignore: Er: P ws.Range("A2").Errors(3).Ignore: Er
    ws.Range("A1").Errors(3).Ignore = True: Note: ws.Range("A1").Value = "'6": P ws.Range("A1").Errors(3).Ignore: Er: P ws.Range("A1").Errors(3).Value: Er
    ws.Range("A1").Copy ws.Range("B1"): P ws.Range("B1").Errors(3).Ignore: Er: ws.Range("A1").ClearContents: ws.Range("A1").Value = "'7": P ws.Range("A1").Errors(3).Ignore: Er
    ws.Range("A1").Clear: ws.Range("A1").Value = "'8": P ws.Range("A1").Errors(3).Ignore: Er
    Marks_Again = Done()
End Function

Private Sub Lay_Table(ws As Worksheet)
    Do While ws.ListObjects.Count > 0: ws.ListObjects(1).Delete: Loop
    ws.Cells.Clear
    ws.Range("B2:D6").Value = [{"a","b","c";1,2,3;4,5,6;7,8,9;10,11,12}]
    ws.ListObjects.Add xlSrcRange, ws.Range("B2:D6"), , xlYes
    ws.Range("B8:D8").Value = [{"x","y","z"}]
    ws.Range("F2:F6").Value = [{"p";"q";"r";"s";"t"}]
    Err.Clear
End Sub

Public Function Shifted_By_Shape() As String
    Dim ws As Worksheet, v As Variant
    On Error Resume Next
    Set ws = Fresh
    For Each v In Array("B3", "B3:C3", "B3:D3", "B3:B4", "C3:C6", "B3:D6", "C3:D4", "C3:D6", "B2:D3", "C2:C6")
        Lay_Table ws: Ps v, ws.Range(v).Delete: Er: P At(ws.ListObjects(1).Range): Er: P Held(ws.Range("B2:G8")): Er
        Lay_Table ws: Ps v, ws.Range(v).Insert: Er: P At(ws.ListObjects(1).Range): Er: P Held(ws.Range("B2:G9")): Er
    Next
    ' With a direction that a table does not take.
    For Each v In Array("B3", "B3:C3", "C3:C6")
        Lay_Table ws: Ps v, ws.Range(v).Delete(xlShiftUp): Er: Lay_Table ws: Ps v, ws.Range(v).Delete(xlShiftToLeft): Er: P Held(ws.Range("B2:G8")): Er
        Lay_Table ws: Ps v, ws.Range(v).Insert(xlShiftDown): Er: Lay_Table ws: Ps v, ws.Range(v).Insert(xlShiftToRight): Er: P Held(ws.Range("B2:G8")): Er
    Next
    Shifted_By_Shape = Done()
End Function

Public Function Notes_Further() As String
    Dim ws As Worksheet, c As CommentThreaded, a As CommentThreaded
    On Error Resume Next
    Set ws = Fresh
    ws.Range("B2:C3").Merge
    P TypeName(ws.Range("B2:C3").AddComment("merged")): Er: P ws.Comments.Count: Er: P ws.Comments(1).Parent.Address: Er: P ws.Range("C3").Comment Is Nothing: Er: P ws.Range("B2:C3").Comment Is Nothing: Er: P ws.Range("C3").AddComment("part"): Er
    P ws.Range("A1").NoteText(""): Er: P ws.Range("A1").Comment Is Nothing: Er
    P ws.Range("A1").NoteText("abc", 5): Er: P ws.Range("A1").Comment.Text: Er: P ws.Range("A1").NoteText("", 1): Er: P ws.Range("A1").Comment.Text: Er
    P ws.Range("E1:E2").NoteText("two"): Er: P ws.Range("E1").Comment Is Nothing: Er: P ws.Range("E2").Comment Is Nothing: Er: P ws.Range("A1:A2").Comment Is Nothing: Er
    ws.Range("A5").AddComment "x": ws.Range("A5").Comment.Shape.TextFrame.Characters.Font.Bold = False: P Len(ws.Range("A5").Comment.Author) > 0: Er
    P ws.Range("A5").Comment.Shape.TextFrame.Characters.Text: Er: P ws.Range("A5").Comment.Shape.TextFrame.Characters(1, 1).Font.Bold: Er: P ws.Range("A5").Comment.Shape.TextFrame.Characters.Font.Name: Er: P ws.Range("A5").Comment.Shape.TextFrame.Characters.Font.Size: Er
    P ws.Range("A5").Comment.Shape.Width: Er: P ws.Range("A5").Comment.Shape.Height: Er: P ws.Range("A5").Comment.Shape.Visible: Er: P ws.Range("A5").Comment.Shape.Type: Er: P ws.Shapes.Count: Er
    Set c = ws.Range("D1").AddCommentThreaded("ask"): Set a = c.AddReply("one"): Note
    P c.Replies(1).Resolved: Er: c.Replies(1).Resolved = True: Note: P c.Resolved: Er: c.Resolved = False: Note: P c.Replies(1).Replies.Count: Er: P TypeName(c.Replies(1).AddReply("x")): Er: P c.Replies.Count: Er: P c.Replies(9).Text: Er: P c.Replies(0).Text: Er
    P TypeName(c.Parent): Er: P TypeName(c.Replies): Er: P TypeName(c.Replies.Parent): Er: P TypeName(ws.CommentsThreaded.Parent): Er: P TypeName(ws.Comments.Parent): Er: P c.Replies(1).Next Is Nothing: Er: P c.Replies(1).Previous Is Nothing: Er: P TypeName(c.Author.Parent): Er
    P ws.Range("D1").NoteText: Er: P ws.Range("D1").NoteText("t"): Er: P ws.Range("D1").Comment Is Nothing: Er: P c.Text: Er
    P ws.CommentsThreaded(9).Text: Er: P ws.CommentsThreaded("x").Text: Er: P ws.Comments("x").Text: Er: P c.AddReply("").Text: Er: P c.AddReply.Text: Er: P ws.Range("D3").AddCommentThreaded("").Text: Er
    Notes_Further = Done()
End Function

Public Function Links_Texts() As String
    Dim ws As Worksheet, h As Hyperlink
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = "old": Set h = ws.Hyperlinks.Add(ws.Range("A1"), "https://example.com", , , "new"): Note: P ws.Range("A1").Value: Er: P h.TextToDisplay: Er
    ws.Range("A2").Value = 5: Set h = ws.Hyperlinks.Add(ws.Range("A2"), "https://example.com", , , "new"): Note: P ws.Range("A2").Value: Er
    ws.Range("A3").Formula = "=1+1": Set h = ws.Hyperlinks.Add(ws.Range("A3"), "https://example.com", , , "new"): Note: P ws.Range("A3").Formula: Er
    ws.Range("A4").Formula = "=""a""&1": Set h = ws.Hyperlinks.Add(ws.Range("A4"), "https://example.com"): Note: P ws.Range("A4").Formula: Er: P h.TextToDisplay: Er: h.TextToDisplay = "z": Note: P ws.Range("A4").Formula: Er
    ws.Range("A5").Value = "old": Set h = ws.Hyperlinks.Add(ws.Range("A5"), "https://example.com"): Note: P ws.Range("A5").Value: Er: P TypeName(h.Parent): Er: P TypeName(ws.Hyperlinks.Parent): Er: P TypeName(ws.Range("A1").Hyperlinks.Parent): Er
    Links_Texts = Done()
End Function

Public Function Links_Mailed() As String
    Dim ws As Worksheet, h As Hyperlink
    On Error Resume Next
    Set ws = Fresh
    Set h = ws.Hyperlinks.Add(ws.Range("A6"), "mailto:someone@example.com"): P h.EmailSubject: Er: h.EmailSubject = "Hi there & more": Note: P h.Address: Er: P h.EmailSubject: Er: P h.TextToDisplay: Er
    Set h = ws.Hyperlinks.Add(ws.Range("A7"), "https://example.com"): P h.EmailSubject: Er: h.EmailSubject = "Hi": Note: P h.Address: Er: P h.EmailSubject: Er
    Links_Mailed = Done()
End Function

Public Function Links_Counted() As String
    Dim ws As Worksheet, h As Hyperlink, v As Variant
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = 1: ws.Hyperlinks.Add ws.Range("A1"), "https://example.com": ws.Hyperlinks.Add ws.Range("A3"), "https://example.com"
    ws.Hyperlinks.Add ws.Range("C2:E4"), "https://example.com/c": Note
    For Each v In Array("C2", "C2:E4", "C2:D3", "B1:C2", "B1:F5", "E4:G9", "C2:E9", "A1:A4,C2", "D:D", "3:3", "A1:A3", "1:10")
        P v & " " & ws.Range(v).Hyperlinks.Count: Er
    Next
    P ws.Range("C3").Value: Er: P ws.Range("E4").Font.Underline: Er
    Links_Counted = Done()
End Function

Public Function Links_Partly() As String
    Dim ws As Worksheet, h As Hyperlink
    On Error Resume Next
    Set ws = Fresh
    ws.Hyperlinks.Add ws.Range("C2:E4"), "https://example.com/c": Note
    ws.Range("D3").Hyperlinks.Delete: Note: P ws.Hyperlinks.Count: Er: P ws.Range("C2").Hyperlinks.Count: Er: P ws.Range("C2").Font.Underline: Er
    ws.Range("C2:E4").Clear: ws.Hyperlinks.Add ws.Range("C2:E4"), "https://example.com/c": P ws.Hyperlinks.Count: Er: ws.Range("D3").ClearHyperlinks: Note: P ws.Hyperlinks.Count: Er: P ws.Range("C2").Hyperlinks.Count: Er: P ws.Range("E4").Hyperlinks.Count: Er
    Links_Partly = Done()
End Function

Public Function Links_Over() As String
    Dim ws As Worksheet, h As Hyperlink
    On Error Resume Next
    Set ws = Fresh
    ws.Hyperlinks.Add ws.Range("C2:E4"), "https://example.com/c": ws.Hyperlinks.Add ws.Range("D3"), "https://example.com/d": Note: P ws.Range("C2").Hyperlinks.Count: Er: P ws.Range("C2").Hyperlinks(1).Range.Address: Er: P ws.Range("D3").Hyperlinks(1).Address: Er: P ws.Range("E4").Hyperlinks(1).Address: Er: P ws.Hyperlinks.Count: Er
    ws.Range("C2:E4").Clear: P ws.Hyperlinks.Count: Er: ws.Hyperlinks.Add ws.Range("C2:E4"), "https://example.com/c": ws.Range("C2").Clear: P ws.Range("E4").Hyperlinks.Count: Er: P ws.Range("E4").Hyperlinks(1).Range.Address: Er: P ws.Hyperlinks.Count: Er
    Links_Over = Done()
End Function

Public Function Links_Of_Areas() As String
    Dim ws As Worksheet, h As Hyperlink
    On Error Resume Next
    Set ws = Fresh
    ws.Hyperlinks.Add ws.Range("H1,H3"), "https://example.com/h": Note: P ws.Range("H1").Hyperlinks.Count: Er: P ws.Range("H3").Hyperlinks.Count: Er: P ws.Hyperlinks.Count: Er: P ws.Range("H1").Hyperlinks(1).Range.Address: Er
    Links_Of_Areas = Done()
End Function

Public Function Links_By_Text() As String
    Dim ws As Worksheet, h As Hyperlink
    On Error Resume Next
    Set ws = Fresh
    ws.Hyperlinks.Add ws.Range("A1"), "https://example.com": P ws.Hyperlinks(0).Address: Er: P ws.Hyperlinks(2).Address: Er: P ws.Hyperlinks("1").Address: Er: P ws.Range("A1").Hyperlinks("A1").Address: Er: P ws.Range("A1").Hyperlinks("x").Address: Er
    Links_By_Text = Done()
End Function

Public Function Links_Emptied() As String
    Dim ws As Worksheet, h As Hyperlink
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A5").Value = "old": Set h = ws.Hyperlinks.Add(ws.Range("A5"), "https://example.com"): h.TextToDisplay = "": Note: P ws.Range("A5").Value: Er: P h.TextToDisplay: Er: P ws.Range("A5").Hyperlinks.Count: Er
    h.SubAddress = "A1": Note: P h.SubAddress: Er: h.SubAddress = "": Note: P h.SubAddress: Er: P h.Address: Er
    h.Address = "": Note: P h.Address: Er: P ws.Range("A5").Hyperlinks.Count: Er
    Links_Emptied = Done()
End Function

Public Function Links_Of_Shapes() As String
    Dim ws As Worksheet, h As Hyperlink
    On Error Resume Next
    Set ws = Fresh
    Set h = ws.Hyperlinks.Add(ws.Range("A1"), "https://example.com"): P h.Type: Er: P TypeName(h.Range): Er: P TypeName(h.Shape): Er
    Links_Of_Shapes = Done()
End Function

Public Function Rules_Given() As String
    Dim ws As Worksheet, f As Object, v As Variant, i As Long
    On Error Resume Next
    Set ws = Fresh
    For Each v In Array("1.5", "1,5", 1.5, "=1,5", "abc", "=""abc""", "A1", "=A1", True, "TRUE", "WAHR", "=WAHR", "=TRUE", DateSerial(2024, 1, 2), "1/2/2024", "1.2.2024", "", "5 %", "12 " & ChrW(8364), "1e3", " 7")
        ws.Cells.FormatConditions.Delete: Set f = Nothing: Set f = ws.Range("A1:A3").FormatConditions.Add(xlCellValue, xlGreater, v): Note: P f.Formula1: Er
    Next
    For i = -1 To 18
        ws.Cells.FormatConditions.Delete: Set f = Nothing: Set f = ws.Range("A1:A3").FormatConditions.Add(i): Note: If Not f Is Nothing Then Ps i, TypeName(f), f.Type: Er
    Next
    For Each v In Array(xlTextString, xlBlanksCondition, xlNoBlanksCondition, xlErrorsCondition, xlNoErrorsCondition, xlTimePeriod, xlCellValue, xlExpression)
        ws.Cells.FormatConditions.Delete: Set f = Nothing
        Set f = ws.Range("A1:A3").FormatConditions.Add(Type:=v, Operator:=xlEqual, Formula1:="=1", String:="x", TextOperator:=xlContains, DateOperator:=xlToday): Note: Ps v, f.Type, f.StopIfTrue, f.Priority: Er: f.StopIfTrue = False: Note: P f.StopIfTrue: Er
    Next
    P TypeName(f.Parent): Er: P TypeName(ws.Range("A1").FormatConditions.Parent): Er: P TypeName(ws.Range("A1").FormatConditions): Er: P f.Parent.Address: Er: P f.AppliesTo.Address: Er: P ws.Range("A2").FormatConditions(1).Parent.Address: Er: P f.PTCondition: Er
    P ws.Range("A1").FormatConditions("x").Type: Er: P ws.Range("A1").FormatConditions(0).Type: Er
    Set f = ws.Range("C1").FormatConditions.AddColorScale(3): P TypeName(f.Parent): Er: P f.PTCondition: Er: P f.StopIfTrue: Er: P f.ScopeType: Er
    Set f = ws.Range("C1").FormatConditions.AddTop10: P f.ScopeType: Er: P f.CalcFor: Er: f.CalcFor = xlColGroups: Note: P f.CalcFor: Er: f.ScopeType = xlFieldsScope: Note: P f.StopIfTrue: Er
    Rules_Given = Done()
End Function

Public Function Rules_Placed() As String
    Dim ws As Worksheet, f As Object
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C5").Value = [{5,1,5;1,5,1;5,1,5;1,5,1;5,5,5}]
    ' What a formula is relative to: the active cell within, beside and behind the cells.
    ws.Range("A1").Select: Set f = ws.Range("A1:C5").FormatConditions.Add(xlExpression, , "=A1>1"): f.Interior.Color = 255: P Seen(ws.Range("A1:C5")): Er: P f.Formula1: Er
    ws.Range("B2").Select: P f.Formula1: Er: ws.Range("E9").Select: P f.Formula1: Er
    ws.Cells.FormatConditions.Delete: ws.Range("B2").Select: Set f = ws.Range("A1:C5").FormatConditions.Add(xlExpression, , "=A1>1"): f.Interior.Color = 255: P Seen(ws.Range("A1:C5")): Er: P f.Formula1: Er
    ws.Cells.FormatConditions.Delete: ws.Range("E9").Select: Set f = ws.Range("A1:C5").FormatConditions.Add(xlExpression, , "=A1>1"): f.Interior.Color = 255: P Seen(ws.Range("A1:C5")): Er: P f.Formula1: Er
    ws.Cells.FormatConditions.Delete: Set f = ws.Range("A1:C5").FormatConditions.Add(xlExpression, , "=E9>1"): f.Interior.Color = 255: P Seen(ws.Range("A1:C5")): Er: P f.Formula1: Er
    ' Read again from another cell, changed there.
    ws.Range("B2").Select: P f.Formula1: Er: f.Modify xlExpression, , "=B2>1": Note: P Seen(ws.Range("A1:C5")): Er: P f.Formula1: Er
    ' Areas; the second before the first.
    ws.Cells.FormatConditions.Delete: ws.Range("A1").Select: Set f = ws.Range("C2:C5,A1:A3").FormatConditions.Add(xlExpression, , "=A1>1"): Note: f.Interior.Color = 255: P Seen(ws.Range("A1:C5")): Er: P f.Formula1: Er: P f.AppliesTo.Address: Er
    ws.Cells.FormatConditions.Delete: ws.Range("C2").Select: Set f = ws.Range("C2:C5,A1:A3").FormatConditions.Add(xlExpression, , "=C2>1"): Note: f.Interior.Color = 255: P Seen(ws.Range("A1:C5")): Er: P f.Formula1: Er
    ' Another sheet in front.
    ws.Cells.FormatConditions.Delete: ws.Range("B2").Select: ThisWorkbook.Worksheets("Sheet1").Activate: ThisWorkbook.Worksheets("Sheet1").Range("D4").Select
    Set f = ws.Range("A1:C5").FormatConditions.Add(xlExpression, , "=D4>1"): Note: f.Interior.Color = 255: P Seen(ws.Range("A1:C5")): Er: P f.Formula1: Er
    ws.Activate: P f.Formula1: Er
    ' The values of a cell rule alike.
    ws.Cells.FormatConditions.Delete: ws.Range("B2").Select: Set f = ws.Range("A1:A5").FormatConditions.Add(xlCellValue, xlEqual, "=B1"): Note: f.Interior.Color = 255: P Seen(ws.Range("A1:A5")): Er: P f.Formula1: Er
    ' Text rules whose text is a cell, and their formulas.
    ws.Cells.FormatConditions.Delete: ws.Range("B2").Select: Set f = ws.Range("A1:A5").FormatConditions.Add(Type:=xlTextString, String:="=B1", TextOperator:=xlContains): Note: P f.Text: Er: P f.Formula1: Er
    f.Text = "new": Note: P f.Text: Er: P f.Formula1: Er: f.TextOperator = xlBeginsWith: Note: P f.TextOperator: Er: P f.Formula1: Er
    ws.Cells.FormatConditions.Delete: Set f = ws.Range("A1:A5").FormatConditions.Add(Type:=xlTimePeriod, DateOperator:=xlToday): P f.Formula1: Er: f.DateOperator = xlTomorrow: Note: P f.DateOperator: Er: P f.Formula1: Er
    Rules_Placed = Done()
End Function

Public Function Rules_Looking() As String
    Dim ws As Worksheet, f As Object
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = 1: ws.Range("A1").Select
    Set f = ws.Range("A1").FormatConditions.Add(xlExpression, , "=TRUE"): Note: P f.Formula1: Er: Set f = ws.Range("A1").FormatConditions.Add(xlExpression, , "=1=1"): Note
    Ps f.Interior.Color, f.Interior.ColorIndex, f.Interior.Pattern, f.Interior.PatternColor, f.Interior.PatternColorIndex, f.Interior.ThemeColor, f.Interior.TintAndShade: Er
    P f.Interior.Pattern: Er: P f.Interior.Color: Er: P f.Interior.ColorIndex: Er: P f.Interior.PatternColor: Er: P f.Interior.ThemeColor: Er: P f.Interior.TintAndShade: Er: P f.Interior.Gradient Is Nothing: Er
    P f.Font.Color: Er: P f.Font.ColorIndex: Er: P f.Font.ThemeColor: Er: P f.Font.TintAndShade: Er: P f.Font.Bold: Er: P f.Font.Italic: Er: P f.Font.FontStyle: Er: P f.Font.Underline: Er: P f.Font.Superscript: Er: P f.Font.Shadow: Er
    P f.Borders.LineStyle: Er: P f.Borders(xlLeft).LineStyle: Er: P f.Borders(xlLeft).Color: Er: P f.Borders(xlLeft).Weight: Er: P f.Borders(xlLeft).ColorIndex: Er: P f.Borders.Count: Er
    f.Interior.Pattern = xlGray50: Note: P f.Interior.Pattern: Er: P f.Interior.Color: Er: P f.Interior.PatternColor: Er: f.Interior.PatternColor = vbRed: Note: P f.Interior.PatternColor: Er: P ws.Range("A1").DisplayFormat.Interior.Pattern: Er: P ws.Range("A1").DisplayFormat.Interior.PatternColor: Er
    f.Interior.Color = vbYellow: Note: P f.Interior.Pattern: Er: P f.Interior.Color: Er
    f.Interior.Pattern = xlNone: Note: P f.Interior.Pattern: Er: P f.Interior.Color: Er
    f.Interior.Pattern = xlPatternLinearGradient: Note: P TypeName(f.Interior.Gradient): Er: P f.Interior.Gradient.Degree: Er: P f.Interior.Gradient.ColorStops.Count: Er
    f.Interior.ThemeColor = xlThemeColorAccent2: Note: f.Interior.TintAndShade = 0.5: Note: P f.Interior.ThemeColor: Er: P f.Interior.TintAndShade: Er: P f.Interior.Pattern: Er
    f.Interior.ColorIndex = 5: Note: P f.Interior.ColorIndex: Er: f.Interior.ColorIndex = xlNone: Note: P f.Interior.ColorIndex: Er: P f.Interior.Pattern: Er
    f.Font.Underline = xlUnderlineStyleDouble: Note: P f.Font.Underline: Er: f.Font.Underline = xlUnderlineStyleSingleAccounting: Note: P f.Font.Underline: Er: f.Font.FontStyle = "Bold": Note: P f.Font.FontStyle: Er: f.Font.FontStyle = "Fett Kursiv": Note: P f.Font.Bold: Er: P f.Font.Italic: Er: f.Font.Superscript = True: Note
    f.Font.Bold = False: Note: P f.Font.Bold: Er: P f.Font.Italic: Er: f.Font.Italic = True: Note: P f.Font.Bold: Er: P f.Font.FontStyle: Er: f.Font.ColorIndex = 3: Note: P f.Font.Color: Er: f.Font.ColorIndex = xlAutomatic: Note: P f.Font.Color: Er: P f.Font.ColorIndex: Er
    f.Borders(xlTop).Weight = xlMedium: Note: P f.Borders(xlTop).LineStyle: Er: f.Borders(xlTop).Weight = xlHairline: Note: P f.Borders(xlTop).LineStyle: Er: P f.Borders(xlTop).Weight: Er: f.Borders(xlTop).LineStyle = xlDouble: Note: P f.Borders(xlTop).LineStyle: Er
    f.Borders(xlRight).Color = vbBlue: Note: P f.Borders(xlRight).LineStyle: Er: P f.Borders(xlRight).Color: Er: f.Borders(xlInsideHorizontal).LineStyle = xlContinuous: Note: f.Borders(xlDiagonalDown).LineStyle = xlContinuous: Note
    f.Borders.LineStyle = xlNone: Note: P f.Borders.LineStyle: Er: f.Borders.Color = vbGreen: Note: P f.Borders.Color: Er: P f.Borders.LineStyle: Er
    f.NumberFormat = "": Note: P f.NumberFormat: Er: f.NumberFormat = "[Red]0": Note: P f.NumberFormat: Er: f.NumberFormat = "nonsense[": Note: f.NumberFormat = "General": Note: P f.NumberFormat: Er: f.NumberFormat = "Standard": Note: P f.NumberFormat: Er: f.NumberFormat = "TT.MM.JJJJ": Note: P f.NumberFormat: Er: P ws.Range("A1").Text: Er
    f.NumberFormatLocal = "0": Note
    Rules_Looking = Done()
End Function

Public Function Rules_Scaled() As String
    Dim ws As Worksheet, f As Object, c As Object, v As Variant, i As Long
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:A5").Value = [{1;2;3;4;5}]: ws.Range("B1:B5").Value = [{1;2;3;4;5}]: ws.Range("A1").Select
    Set f = ws.Range("A1:A5").FormatConditions.AddColorScale(3): P f.Formula: Er: f.Formula = "=A1>2": Note: P f.Formula: Er: P f.ScopeType: Er
    Set c = f.ColorScaleCriteria(2): P c.Index: Er
    For Each v In Array(xlConditionValueNumber, xlConditionValuePercent, xlConditionValuePercentile, xlConditionValueFormula, xlConditionValueLowestValue, xlConditionValueHighestValue, xlConditionValueNone, xlConditionValueAutomaticMin, xlConditionValueAutomaticMax, 9)
        c.Type = v: Note: Ps v, c.Type, c.Value: Er
    Next
    c.Type = xlConditionValueNumber: c.Value = 3: Note: P c.Value: Er: c.Value = "=B2": Note: P c.Value: Er: c.Value = "=$B$2": Note: P c.Value: Er: c.Value = "=B2+1": Note: P c.Value: Er: c.Value = "text": Note: P c.Value: Er: c.Value = "2,5": Note: P c.Value: Er: c.Value = "2.5": Note: P c.Value: Er
    c.Type = xlConditionValuePercent: c.Value = 120: Note: P c.Value: Er: c.Value = -1: Note: P c.Value: Er
    f.ColorScaleCriteria(1).Type = xlConditionValueNumber: Note: P f.ColorScaleCriteria(1).Value: Er: f.ColorScaleCriteria(1).Value = 2: Note: P f.ColorScaleCriteria(1).Value: Er: f.ColorScaleCriteria(3).Type = xlConditionValueLowestValue: Note
    P f.ColorScaleCriteria.Count: Er: P TypeName(f.ColorScaleCriteria): Er: P TypeName(c): Er: P TypeName(c.FormatColor): Er: P f.ColorScaleCriteria(0).Type: Er: P f.ColorScaleCriteria(4).Type: Er
    c.FormatColor.ColorIndex = 5: Note: P c.FormatColor.Color: Er: P c.FormatColor.ColorIndex: Er: c.FormatColor.ThemeColor = 5: Note: P c.FormatColor.ThemeColor: Er: c.FormatColor.TintAndShade = 0.4: Note: P c.FormatColor.TintAndShade: Er: c.FormatColor.Color = 255: Note: P c.FormatColor.TintAndShade: Er: P c.FormatColor.ThemeColor: Er
    ws.Cells.FormatConditions.Delete
    Set f = ws.Range("A1:A5").FormatConditions.AddDatabar: P f.Formula: Er: f.MinPoint.Modify xlConditionValueNumber, "=B2": Note: P f.MinPoint.Type: Er: P f.MinPoint.Value: Er: f.MinPoint.Modify xlConditionValueNumber: Note: P f.MinPoint.Value: Er: f.MinPoint.Modify xlConditionValuePercentile, 10: Note: P f.MinPoint.Value: Er: f.MaxPoint.Modify xlConditionValueAutomaticMin: Note: P f.MaxPoint.Type: Er: f.MaxPoint.Modify newtype:=xlConditionValueFormula, newvalue:="=MAX(B1:B5)": Note: P f.MaxPoint.Value: Er: P f.MaxPoint.Type: Er
    P f.NegativeBarFormat.ColorType: Er: P f.NegativeBarFormat.Color.Color: Er: P f.NegativeBarFormat.BorderColorType: Er: P f.NegativeBarFormat.BorderColor.Color: Er
    f.NegativeBarFormat.ColorType = xlDataBarColor: Note: P f.NegativeBarFormat.ColorType: Er: P f.NegativeBarFormat.Color.Color: Er: f.NegativeBarFormat.Color.Color = 255: Note: P f.NegativeBarFormat.Color.Color: Er: f.NegativeBarFormat.ColorType = xlDataBarSameAsPositive: Note: P f.NegativeBarFormat.Color.Color: Er
    f.NegativeBarFormat.BorderColorType = xlDataBarColor: Note: P f.NegativeBarFormat.BorderColorType: Er: P f.NegativeBarFormat.BorderColor.Color: Er: f.BarBorder.Type = xlDataBarBorderSolid: Note: P f.BarBorder.Type: Er: P f.BarBorder.Color.Color: Er: f.NegativeBarFormat.BorderColorType = xlDataBarColor: Note: P f.NegativeBarFormat.BorderColorType: Er: P f.NegativeBarFormat.BorderColor.Color: Er
    f.BarBorder.Color.Color = 65280: Note: P f.BarBorder.Color.Color: Er: f.BarBorder.Type = xlDataBarBorderNone: Note: P f.BarBorder.Color.Color: Er: P f.AxisColor.Color: Er: f.AxisColor.Color = 5: Note: P f.AxisColor.Color: Er: f.AxisPosition = xlDataBarAxisNone: Note: P f.AxisPosition: Er: f.AxisPosition = xlDataBarAxisMidpoint: Note: P f.AxisPosition: Er: f.AxisPosition = 9: Note
    f.Direction = xlLTR: Note: P f.Direction: Er: f.Direction = xlRTL: Note: P f.Direction: Er: f.Direction = 1: Note: f.BarFillType = xlDataBarFillSolid: Note: P f.BarFillType: Er: f.ShowValue = False: Note: P f.ShowValue: Er: f.PercentMax = 90: Note: P f.PercentMax: Er: f.PercentMin = 95: Note: P f.PercentMin: Er: f.PercentMax = 101: Note
    ws.Cells.FormatConditions.Delete
    Set f = ws.Range("A1:A5").FormatConditions.AddIconSetCondition: P f.Formula: Er: P f.PercentileValues: Er: f.PercentileValues = True: Note: P f.IconCriteria(2).Type: Er: P f.IconCriteria(2).Value: Er: f.PercentileValues = False: Note: P f.IconCriteria(2).Type: Er: P f.IconCriteria(3).Value: Er
    For Each v In Array(xlConditionValueNumber, xlConditionValuePercent, xlConditionValuePercentile, xlConditionValueFormula, xlConditionValueLowestValue)
        f.IconCriteria(2).Type = v: Note: Ps v, f.IconCriteria(2).Type, f.IconCriteria(2).Value: Er
    Next
    f.IconCriteria(2).Value = "=$B$2": Note: P f.IconCriteria(2).Value: Er: f.IconCriteria(2).Value = "=B2": Note: P f.IconCriteria(2).Value: Er: f.IconCriteria(2).Operator = xlGreater: Note: P f.IconCriteria(2).Operator: Er: f.IconCriteria(2).Operator = xlLess: Note: P f.IconCriteria(2).Operator: Er
    f.IconCriteria(1).Icon = xlIconGreenFlag: Note: P f.IconSet.ID: Er: P TypeName(f.IconSet): Er: P f.IconSet.Count: Er: P f.IconCriteria(1).Icon: Er: P f.IconCriteria(2).Icon: Er: P f.IconCriteria.Count: Er: f.ReverseOrder = True: Note: P f.ReverseOrder: Er: P f.IconCriteria(1).Icon: Er: P f.IconCriteria(3).Icon: Er: f.ReverseOrder = False: Note: P f.IconCriteria(3).Icon: Er
    f.IconSet = ThisWorkbook.IconSets(xl4RedToBlack): Note: P f.IconSet.ID: Er: P f.IconCriteria.Count: Er: P f.IconCriteria(4).Value: Er: P f.IconCriteria(1).Icon: Er: f.IconSet = 5: Note: P f.IconSet.ID: Er: Set f.IconSet = ThisWorkbook.IconSets(2): Note: P f.IconSet.ID: Er
    Rules_Scaled = Done()
End Function

Public Function Rules_Gone() As String
    Dim ws As Worksheet, f As Object, g As Object
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:A5").Value = 1
    Set f = ws.Range("A1:A5").FormatConditions.Add(xlCellValue, xlEqual, "=1"): Set g = ws.Range("A1:A5").FormatConditions.Add(xlCellValue, xlEqual, "=2")
    f.Delete: Note: P ws.Cells.FormatConditions.Count: Er: P g.Formula1: Er: P g.Priority: Er: P f.Type: Er: P f.Formula1: Er
    ws.Cells.FormatConditions.Delete: P g.Type: Er
    Rules_Gone = Done()
End Function

Public Function Sparks_Further() As String
    Dim ws As Worksheet, g As SparklineGroup, v As Variant, i As Long, s As String
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:D4").Value = [{1,2,3,4;4,-5,6,1;7,8,9,2;3,2,1,5}]
    For i = 1 To 3
        Set g = ws.Range("F" & i).SparklineGroups.Add(i, "A1:D1"): Note: Ps g.Points.Negative.Visible, g.Points.Markers.Visible, g.Points.Highpoint.Visible, g.Axes.Horizontal.Axis.Visible, g.Type, g.DisplayBlanksAs: Er
    Next
    P ws.Cells.SparklineGroups.Count: Er: For i = 1 To 3: P At(ws.Cells.SparklineGroups(i).Location): Er: Next: P ws.Range("F3,F1").SparklineGroups.Count: Er: P At(ws.Range("F3,F1").SparklineGroups(1).Location): Er
    Set g = ws.Range("G1:G4").SparklineGroups.Add(xlSparkLine, "A1:D4"): Note: P g.PlotBy: Er: P g.Item(2).SourceData: Er: P g.Item(2).Location.Address: Er: g.PlotBy = xlSparklineColumnsSquare: Note: P g.PlotBy: Er: P g.Item(2).SourceData: Er: P g.SourceData: Er: g.PlotBy = xlSparklineNonSquare: Note: P g.PlotBy: Er: g.PlotBy = xlSparklineRowsSquare: Note: P g.Item(2).SourceData: Er
    Set g = ws.Range("H1:K1").SparklineGroups.Add(xlSparkLine, "A1:D3"): Note: P g.PlotBy: Er: P g.Item(2).SourceData: Er: g.PlotBy = xlSparklineRowsSquare: Note: P g.PlotBy: Er
    Set g = ws.Range("G1").SparklineGroups(1): g.Axes.Vertical.CustomMinScaleValue = -3: Note: P g.Axes.Vertical.MinScaleType: Er: P g.Axes.Vertical.CustomMinScaleValue: Er: g.Axes.Vertical.MinScaleType = xlSparkScaleCustom: Note: P g.Axes.Vertical.CustomMinScaleValue: Er: g.Axes.Vertical.CustomMinScaleValue = 4: Note: P g.Axes.Vertical.CustomMinScaleValue: Er: g.Axes.Vertical.CustomMinScaleValue = "x": Note: g.Axes.Vertical.MinScaleType = 9: Note
    ws.Range("G2").SparklineGroups.Clear: Note: P g.SourceData: Er: P g.Location.Address: Er: P g.Count: Er: P g.Item(2).SourceData: Er
    ' Copies on the same sheet.
    P ws.Cells.SparklineGroups.Count: Er: ws.Range("F1").Copy ws.Range("F9"): P ws.Cells.SparklineGroups.Count: Er: P At(ws.Range("F1").SparklineGroups(1).Location): Er: P At(ws.Range("F9").SparklineGroups(1).Location): Er: P ws.Range("F9").SparklineGroups(1).SourceData: Er: P ws.Range("F1").SparklineGroups(1).Count: Er
    ws.Range("F1").AutoFill ws.Range("F1:F2"): Note: P ws.Range("F2").SparklineGroups(1).Type: Er: P ws.Range("F2").SparklineGroups(1).SourceData: Er: P ws.Cells.SparklineGroups.Count: Er
    ws.Range("G1").Copy ws.Range("M1:M2"): P ws.Range("M2").SparklineGroups(1).SourceData: Er: P ws.Range("M2").SparklineGroups(1).Location.Address: Er
    ' Other looks.
    Set g = ws.Range("F1").SparklineGroups(1): g.LineWeight = 0: Note: g.LineWeight = 2000: Note: P g.LineWeight: Er: g.LineWeight = 1.13: Note: P g.LineWeight: Er: g.SeriesColor.ThemeColor = 5: Note: P g.SeriesColor.ThemeColor: Er: P g.SeriesColor.TintAndShade: Er: g.SeriesColor.TintAndShade = -0.25: Note: P g.SeriesColor.TintAndShade: Er: g.SeriesColor.ColorIndex = 3: Note: P g.SeriesColor.Color: Er: P g.SeriesColor.ThemeColor: Er
    g.DisplayBlanksAs = xlInterpolated: Note: P g.DisplayBlanksAs: Er: g.DisplayBlanksAs = 9: Note: g.Type = 4: Note: P g.Type: Er
    ws.Range("A6:D6").Value = [{44927,44928,44930,44931}]: g.DateRange = "A6:D6": Note: P g.DateRange: Er: P g.Axes.Horizontal.IsDateAxis: Er: g.ModifyDateRange "A6:C6": Note: P g.DateRange: Er: g.DateRange = "": Note: P g.DateRange: Er: P g.Axes.Horizontal.IsDateAxis: Er
    g.Modify ws.Range("F1:F2"), "A1:D2": Note: P g.Location.Address: Er: P g.SourceData: Er: g.SourceData = "A2:D3": Note: P g.SourceData: Er: Set g.Location = ws.Range("N1:N2"): Note: P g.Location.Address: Er: P g.Item(1).SourceData: Er: g.Item(1).ModifySourceData "A4:D4": Note: P g.SourceData: Er: g.Item(1).ModifyLocation ws.Range("N9"): Note: P g.Location.Address: Er: P g.Item(9).SourceData: Er
    ws.Range("N1").SparklineGroups.Add xlSparkLine, "Sheet1!A1:D1": Note: P ws.Range("N1").SparklineGroups(1).SourceData: Er: P ws.Range("N1").SparklineGroups.Count: Er
    ws.Names.Add "Own", "=Data!$A$1:$D$1": ws.Range("N3").SparklineGroups.Add xlSparkLine, "Own": Note: P ws.Range("N3").SparklineGroups(1).SourceData: Er
    P TypeName(g.Parent): Er: P TypeName(ws.Range("N1").SparklineGroups.Parent): Er: P TypeName(g.Points.Parent): Er: P TypeName(g.Item(1).Parent): Er: P TypeName(g.Axes): Er: P TypeName(g.Axes.Horizontal): Er: P TypeName(g.Axes.Vertical): Er: P TypeName(g.Points.Negative): Er
    ws.Range("N1").Insert xlShiftDown: P ws.Range("N2").SparklineGroups(1).Location.Address: Er: ws.Columns("A").Delete: P ws.Range("F1").SparklineGroups(1).SourceData: Er
    ws.Range("M1").SparklineGroups(1).Delete: Note: P ws.Range("M1").SparklineGroups.Count: Er
    Sparks_Further = Done()
End Function
