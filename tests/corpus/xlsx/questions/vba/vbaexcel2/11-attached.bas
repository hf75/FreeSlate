' What is attached to cells: notes, comments with answers, hyperlinks, validations.
'== Questions
Option Explicit

Public Function Notes() As String
    Dim ws As Worksheet, c As Comment, s As String
    On Error Resume Next
    Set ws = Fresh
    P ws.Range("B2").Comment Is Nothing: Er: P ws.Comments.Count: Er
    Set c = ws.Range("B2").AddComment("first"): Note: P TypeName(c): Er: P c.Text: Er: P c.Visible: Er: P c.Parent.Address: Er: P ws.Comments.Count: Er
    P ws.Range("B2").AddComment("again"): Er
    P ws.Range("A1:B1").AddComment("two cells"): Er: P ws.Comments.Count: Er
    P ws.Range("D1").AddComment.Text: Er: P Len(ws.Range("D1").Comment.Text): Er
    P ws.Range("D2").AddComment(12).Text: Er
    P c.Text("second"): Er: P c.Text: Er
    P c.Text("XX", 2): Er: P c.Text: Er
    P c.Text("yy", 2, False): Er: P c.Text: Er
    P c.Text("end", 99, False): Er: P c.Text: Er
    P c.Text(Text:="new", Overwrite:=True): Er: P c.Text: Er
    P c.Text(""): Er: P c.Text: Er
    c.Visible = True: Note: P c.Visible: Er
    P ws.Range("B2").NoteText: Er: P ws.Range("B2").NoteText("by the old way"): Er: P ws.Range("B2").Comment.Text: Er: P ws.Range("B2").NoteText("mid", 4, 3): Er: P ws.Range("B2").NoteText(, 4, 3): Er
    P ws.Range("F5").NoteText: Er: P ws.Range("F5").NoteText("made"): Er: P ws.Range("F5").Comment.Text: Er
    P ws.Comments(1).Parent.Address: Er: P ws.Comments(2).Parent.Address: Er: P ws.Comments(9): Er
    P ws.Range("B2").Comment.Next.Parent.Address: Er: P ws.Range("B2").Comment.Previous: Er: P ws.Range("F5").Comment.Next: Er
    c.Delete: Note: P ws.Range("B2").Comment Is Nothing: Er
    ws.Range("F5").ClearComments: Note: P ws.Comments.Count: Er
    ws.Range("D1").ClearNotes: Note: P ws.Comments.Count: Er
    ws.Range("A1").ClearComments: Note
    ws.Range("D2").Copy ws.Range("E9"): P ws.Range("E9").Comment.Text: Er
    ws.Rows(5).Insert: P ws.Comments(2).Parent.Address: Er
    ws.Range("D2").ClearContents: P ws.Range("D2").Comment Is Nothing: Er
    ws.Range("D2").Clear: P ws.Range("D2").Comment Is Nothing: Er
    For Each c In ws.Comments
        s = s & c.Parent.Address(False, False) & "=" & c.Text & ";"
    Next
    P s: Er
    Notes = Done()
End Function

Public Function Threads() As String
    Dim ws As Worksheet, c As CommentThreaded
    On Error Resume Next
    Set ws = Fresh
    P ws.Range("B2").CommentThreaded Is Nothing: Er: P ws.CommentsThreaded.Count: Er
    Set c = ws.Range("B2").AddCommentThreaded("ask"): Note: P c.Text: Er: P c.Resolved: Er: P c.Replies.Count: Er: P TypeName(c.Author): Er: P TypeName(c.Date): Er: P c.Parent.Address: Er
    P ws.Range("B2").AddCommentThreaded("ask"): Er
    P c.AddReply("answer").Text: Er: P c.Replies.Count: Er: P c.Replies(1).Text: Er: P c.Replies(1).Parent.Text: Er
    P c.Text("changed"): Er: P c.Text: Er: P c.Text("XX", 2, False): Er: P c.Text: Er
    c.Resolved = True: Note: P c.Resolved: Er: P c.AddReply("late"): Er: c.Resolved = False: Note
    P ws.CommentsThreaded.Count: Er: P ws.Comments.Count: Er: P ws.Range("B2").Comment Is Nothing: Er
    P ws.Range("D2").AddCommentThreaded("other").Text: Er: P c.Next.Text: Er: P c.Previous Is Nothing: Er
    c.Replies(1).Delete: Note: P c.Replies.Count: Er
    c.Delete: Note: P ws.CommentsThreaded.Count: Er: P ws.Range("B2").CommentThreaded Is Nothing: Er
    ws.Range("D2").ClearComments: Note: P ws.CommentsThreaded.Count: Er
    ws.Range("A1").AddComment "note": P ws.Range("A1").AddCommentThreaded("x"): Er
    Threads = Done()
End Function

Public Function Links() As String
    Dim ws As Worksheet, h As Hyperlink
    On Error Resume Next
    Set ws = Fresh
    P ws.Hyperlinks.Count: Er
    Set h = ws.Hyperlinks.Add(ws.Range("A1"), "https://example.com/a?b=1#top"): Note: P TypeName(h): Er: P h.Address: Er: P h.SubAddress: Er: P h.TextToDisplay: Er: P h.ScreenTip: Er: P h.Range.Address: Er: P h.Type: Er: P h.Name: Er: P ws.Range("A1").Value: Er
    P ws.Range("A1").Font.Color: Er: P ws.Range("A1").Font.Underline: Er: P ws.Range("A1").Style.Name: Er
    Set h = ws.Hyperlinks.Add(Anchor:=ws.Range("A2:B3"), Address:="", SubAddress:="Data!C5", ScreenTip:="go", TextToDisplay:="There"): Note: P h.Address: Er: P h.SubAddress: Er: P h.TextToDisplay: Er: P h.ScreenTip: Er: P h.Range.Address: Er: P Held(ws.Range("A2:B3")): Er
    ws.Range("A5").Value = 12.5: Set h = ws.Hyperlinks.Add(ws.Range("A5"), "https://example.com"): Note: P ws.Range("A5").Value: Er: P h.TextToDisplay: Er
    Set h = ws.Range("A6").Hyperlinks.Add(ws.Range("A7"), "https://example.com/x"): Note: P h.Range.Address: Er
    Set h = ws.Hyperlinks.Add(ws.Range("A8"), "mailto:someone@example.com?subject=Hello"): Note: P h.EmailSubject: Er: P h.Address: Er: P ws.Range("A8").Value: Er
    Set h = ws.Hyperlinks.Add(ws.Range("A9"), "", "nowhere!!"): Note: P h.SubAddress: Er: P ws.Range("A9").Value: Er
    Set h = ws.Hyperlinks.Add(ws.Range("A10"), "book.xlsx", "Sheet1!A1"): Note: P h.Address: Er: P h.SubAddress: Er: P ws.Range("A10").Value: Er
    P ws.Hyperlinks.Add(ws.Range("A11"), ""): Er
    P ws.Hyperlinks.Count: Er: P ws.Hyperlinks(1).Address: Er: P ws.Hyperlinks(99): Er: P ws.Range("A1:A5").Hyperlinks.Count: Er: P ws.Range("B3").Hyperlinks(1).SubAddress: Er: P ws.Range("C1").Hyperlinks.Count: Er: P ws.Range("C1").Hyperlinks(1): Er
    Set h = ws.Range("A1").Hyperlinks(1): h.TextToDisplay = "Shown": Note: P ws.Range("A1").Value: Er: h.Address = "https://example.org/": Note: P h.Address: Er: h.SubAddress = "part": Note: P h.SubAddress: Er: h.ScreenTip = "tip": Note: P h.ScreenTip: Er
    ws.Range("A1").Value = "typed": P h.TextToDisplay: Er: P ws.Range("A1").Hyperlinks.Count: Er
    h.Delete: Note: P ws.Range("A1").Hyperlinks.Count: Er: P ws.Range("A1").Value: Er: P ws.Range("A1").Font.Underline: Er: P ws.Range("A1").Style.Name: Er
    ws.Range("A5").ClearHyperlinks: Note: P ws.Range("A5").Hyperlinks.Count: Er: P ws.Range("A5").Font.Underline: Er: P ws.Range("A5").Value: Er
    ws.Range("A7").Hyperlinks.Delete: Note: P ws.Range("A7").Hyperlinks.Count: Er: P ws.Range("A7").Font.Underline: Er
    ws.Range("A8").ClearContents: P ws.Range("A8").Hyperlinks.Count: Er: ws.Range("A8").Clear: P ws.Range("A8").Hyperlinks.Count: Er
    ws.Range("A2").Copy ws.Range("D2"): P ws.Range("D2").Hyperlinks(1).SubAddress: Er: P ws.Range("D2").Hyperlinks(1).Range.Address: Er
    ws.Range("F1").Formula = "=HYPERLINK(""https://example.com"",""f"")": P ws.Range("F1").Hyperlinks.Count: Er: P ws.Range("F1").Value: Er
    ws.Range("F2").Value = "https://example.com": P ws.Range("F2").Hyperlinks.Count: Er
    ws.Hyperlinks.Delete: Note: P ws.Hyperlinks.Count: Er
    Links = Done()
End Function

Public Function Validations() As String
    Dim ws As Worksheet, v As Validation
    On Error Resume Next
    Set ws = Fresh
    Set v = ws.Range("A1").Validation: P v Is Nothing: Er: P v.Type: Er: P v.Value: Er: P v.Formula1: Er: P v.InCellDropdown: Er: P v.ErrorMessage: Er
    v.Add xlValidateWholeNumber, xlValidAlertStop, xlBetween, "1", "10": Note: P v.Type: Er: P v.AlertStyle: Er: P v.Operator: Er: P v.Formula1: Er: P v.Formula2: Er: P v.IgnoreBlank: Er: P v.InCellDropdown: Er: P v.ShowError: Er: P v.ShowInput: Er: P v.ErrorTitle: Er: P v.InputMessage: Er: P v.IMEMode: Er: P v.Value: Er
    ws.Range("A1").Value = 5: Note: P v.Value: Er: ws.Range("A1").Value = 50: Note: P v.Value: Er: P ws.Range("A1").Value: Er
    v.Add xlValidateWholeNumber, , , "1", "10": Note
    v.Modify xlValidateDecimal, xlValidAlertWarning, xlGreater, "2.5": Note: P v.Type: Er: P v.Formula1: Er: P v.AlertStyle: Er: P v.Operator: Er
    v.Modify Formula1:="3.5": Note: P v.Type: Er: P v.Formula1: Er
    v.Delete: Note: P v.Type: Er
    With ws.Range("B1:B3").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="Yes,No,Perhaps"
        .IgnoreBlank = True
        .InCellDropdown = True
        .InputTitle = "Choose"
        .ErrorTitle = "Wrong"
        .InputMessage = "one of three"
        .ErrorMessage = "not of the list"
        .ShowInput = True
        .ShowError = True
    End With
    Note
    P ws.Range("B2").Validation.Type: Er: P ws.Range("B2").Validation.Formula1: Er: P ws.Range("B2").Validation.InputTitle: Er: P ws.Range("B2").Validation.ErrorMessage: Er: P ws.Range("B1:B5").Validation.Type: Er: P ws.Range("B1:B3").Validation.Formula1: Er
    ws.Range("B1").Value = "No": P ws.Range("B1").Validation.Value: Er: ws.Range("B1").Value = "no": P ws.Range("B1").Validation.Value: Er: ws.Range("B1").Value = "Maybe": P ws.Range("B1").Validation.Value: Er: P ws.Range("B1:B3").Validation.Value: Er
    ws.Range("D1:D3").Value = Application.Transpose(Array("a", "b", "c"))
    ws.Range("C1").Validation.Add xlValidateList, , , "=$D$1:$D$3": Note: P ws.Range("C1").Validation.Formula1: Er: ws.Range("C1").Value = "b": P ws.Range("C1").Validation.Value: Er
    ws.Range("C2").Validation.Add xlValidateList, , , "1;2;3": Note: P ws.Range("C2").Validation.Formula1: Er
    ws.Range("C3").Validation.Add xlValidateList, , , "": Note
    ws.Range("C3").Validation.Add xlValidateList: Note
    ws.Range("C3").Validation.Add xlValidateList, , , String(300, "x"): Note
    ws.Range("E5").Select: ws.Range("E5:E7").Validation.Add xlValidateCustom, , , "=E5>$D$1": Note: P ws.Range("E5").Validation.Formula1: Er: P ws.Range("E6").Validation.Formula1: Er: ws.Range("E6").Select: P ws.Range("E6").Validation.Formula1: Er
    ws.Range("F1").Validation.Add xlValidateDate, , xlGreaterEqual, "1/15/2024": Note: P ws.Range("F1").Validation.Formula1: Er: ws.Range("F1").Value = DateSerial(2024, 1, 14): P ws.Range("F1").Validation.Value: Er
    ws.Range("F2").Validation.Add xlValidateDate, , xlGreaterEqual, DateSerial(2024, 1, 15): Note: P ws.Range("F2").Validation.Formula1: Er
    ws.Range("F3").Validation.Add xlValidateTime, , xlLess, "12:00": Note: P ws.Range("F3").Validation.Formula1: Er
    ws.Range("F4").Validation.Add xlValidateTextLength, , xlLessEqual, 5: Note: P ws.Range("F4").Validation.Formula1: Er: ws.Range("F4").Value = "abcdef": P ws.Range("F4").Validation.Value: Er
    ws.Range("F5").Validation.Add xlValidateInputOnly: Note: P ws.Range("F5").Validation.Type: Er
    ws.Range("F6").Validation.Add xlValidateDecimal, , xlEqual, 1.5: Note: P ws.Range("F6").Validation.Formula1: Er
    ws.Range("F7").Validation.Add xlValidateDecimal, , xlEqual, "1,5": Note: P ws.Range("F7").Validation.Formula1: Er
    ws.Range("F8").Validation.Add xlValidateWholeNumber, , xlBetween, "5", "1": Note
    ws.Range("F9").Validation.Add xlValidateWholeNumber, , xlBetween, "5": Note
    ws.Range("F10").Validation.Add 9, , xlBetween, "5": Note
    ws.Range("F11").Validation.Add xlValidateCustom, , , "=SUMME(1;2)": Note
    P ws.Cells.SpecialCells(xlCellTypeAllValidation).Address: Er: P ws.Range("B1").SpecialCells(xlCellTypeSameValidation).Address: Er
    ws.Range("B1").Copy ws.Range("H1"): P ws.Range("H1").Validation.Formula1: Er
    ws.Range("B2").Validation.InputTitle = String(33, "x"): Note: ws.Range("B2").Validation.InputMessage = String(256, "x"): Note: P Len(ws.Range("B2").Validation.InputMessage): Er
    ws.Cells.Validation.Delete: Note: P ws.Cells.SpecialCells(xlCellTypeAllValidation): Er
    ws.Range("A9").Validation.Add -1: Note
    Validations = Done()
End Function
