' What is given to most of the rows or columns up to the last ones belongs to the sheet or to the columns: widths, heights and formats. What follows the
' sizes of cells: diagrams. And rules that ask for a text, over cells that hold something else.
Option Explicit

Private Function Wide(w As Worksheet) As String
    Dim c As Long, s As String
    For c = 1 To 8
        s = s & " " & w.Columns(c).ColumnWidth & IIf(w.Columns(c).UseStandardWidth, "s", "")
    Next
    Wide = w.StandardWidth & ":" & s & " " & w.Columns(16384).ColumnWidth
End Function

Private Function High(w As Worksheet) As String
    Dim r As Long, s As String
    For r = 1 To 10
        s = s & " " & w.Rows(r).RowHeight & IIf(w.Rows(r).UseStandardHeight, "s", "") & IIf(w.Rows(r).Hidden, "h", "")
    Next
    High = w.StandardHeight & ":" & s & " " & w.Rows(1048576).RowHeight & IIf(w.Rows(1048576).UseStandardHeight, "s", "")
End Function

Private Function Filled() As Worksheet
    Set Filled = Fresh()
    Filled.Range("B3").Value = "x"
End Function

Function Widths() As String
    Dim w As Worksheet
    On Error Resume Next
    Set w = Fresh()
    w.Columns.ColumnWidth = 10: T Wide(w)
    w.StandardWidth = 14: T Wide(w)
    w.Columns(3).ColumnWidth = 30: T Wide(w)
    w.Columns.ColumnWidth = 9: T Wide(w)
    w.StandardWidth = 9: T Wide(w)
    w.StandardWidth = 12: T Wide(w)
    w.Columns("B:D").ColumnWidth = 12: T Wide(w)
    w.StandardWidth = 8: T Wide(w)
    w.Cells.ColumnWidth = 11: T Wide(w)
    w.Columns(2).ColumnWidth = 5
    w.Columns("A:XFD").ColumnWidth = 6: T Wide(w)
    w.StandardWidth = 13: T Wide(w)
    w.Columns("A:XFC").ColumnWidth = 6: T Wide(w)
    w.StandardWidth = 10: T Wide(w)
    w.Columns("C:XFD").ColumnWidth = 4: T Wide(w)
    w.StandardWidth = 16: T Wide(w)
    Set w = Fresh()
    w.Columns("C:XFD").ColumnWidth = 4: T Wide(w)
    w.StandardWidth = 16: T Wide(w)
    Set w = Fresh()
    w.Columns("B").Hidden = True
    w.Columns("A:XFD").ColumnWidth = 3: T Wide(w)
    w.Columns("XFD").ColumnWidth = 30: T Wide(w)
    w.Range("D2:XFD2").ColumnWidth = 7: T Wide(w)
    Widths = Done()
End Function

' From how many columns and rows on.
Function Most() As String
    Dim w As Worksheet, n As Variant
    On Error Resume Next
    Set w = Fresh()
    For Each n In Array(2, 100, 8191, 8192, 8193, 16000)
        w.Columns.ColumnWidth = 8
        w.Range(w.Columns(16384 - n + 1), w.Columns(16384)).ColumnWidth = 5
        Ps n, w.StandardWidth
    Next
    For Each n In Array(2, 100, 1000, 524289, 1000000)
        w.Rows.RowHeight = 15
        w.Range(w.Rows(1048576 - n + 1), w.Rows(1048576)).RowHeight = 30
        Ps n, w.StandardHeight
    Next
    Most = Done()
End Function

Function Heights() As String
    Dim w As Worksheet
    On Error Resume Next
    Set w = Filled()
    w.Rows.RowHeight = 20: T High(w): P w.UsedRange
    w.Rows(2).RowHeight = 40: T High(w): P w.UsedRange
    w.Rows.AutoFit: T High(w): P w.UsedRange
    w.Cells.RowHeight = 7.5
    w.Range("B3").Font.Size = 30: T High(w)
    w.Cells.RowHeight = w.StandardHeight: T High(w)
    Set w = Filled()
    w.Range("B2").Font.Size = 30
    w.Rows("4:1048576").RowHeight = 20: T High(w): P w.UsedRange
    w.Rows("6:1048576").RowHeight = 30: T High(w): P w.UsedRange
    w.Rows("5:1048576").AutoFit: T High(w)
    Set w = Filled()
    w.Cells.RowHeight = 20
    w.Range("B9").Font.Size = 30
    w.Range("B8").Value = "y": T High(w): P w.UsedRange
    w.Rows(3).AutoFit
    w.Rows(5).AutoFit
    w.Rows(9).AutoFit: T High(w)
    w.Rows(5).Insert: T High(w): P w.UsedRange
    w.Rows(5).Delete: T High(w): P w.UsedRange
    Set w = Filled()
    w.Rows(2).Hidden = True
    w.Rows(4).RowHeight = 15
    w.Rows(5).RowHeight = 0
    w.Range("B6").Font.Size = 20
    w.Rows(7).RowHeight = 30
    w.Rows(7).Hidden = True: T High(w)
    w.Rows("3:1048576").Hidden = True: T High(w): P w.UsedRange
    w.Cells.RowHeight = 20: T High(w): P w.UsedRange
    w.Rows("5:1048576").Hidden = True: T High(w)
    w.Rows("5:1048576").Hidden = False: T High(w)
    w.Rows("5:1048576").UseStandardHeight = True: T High(w): P w.UsedRange
    w.Cells.UseStandardHeight = True: T High(w): P w.UsedRange
    w.Cells.RowHeight = 20
    w.Rows(4).UseStandardHeight = True: T High(w): P w.UsedRange
    Set w = Filled()
    w.Cells.Font.Size = 20: T High(w): P w.UsedRange
    w.Cells.RowHeight = 40: T High(w): P w.UsedRange
    w.Rows.AutoFit: T High(w)
    Heights = Done()
End Function

Private Function Looks(w As Worksheet) As String
    Dim r As Variant, c As Long, s As String
    For Each r In Array(1, 3, 4, 5, 6, 8, 1048575, 1048576)
        s = s & " " & r & ":"
        For c = 2 To 6
            s = s & IIf(w.Cells(r, c).Interior.ColorIndex = -4142, "-", w.Cells(r, c).Interior.ColorIndex) & IIf(w.Cells(r, c).Font.Bold, "b", "")
        Next
    Next
    Looks = w.UsedRange.Address(False, False) & s
End Function

Private Function Edges(w As Worksheet) As String
    Dim r As Variant, c As Long, k As Variant, s As String
    For Each r In Array(3, 4, 5, 6, 7, 1048575, 1048576)
        s = s & " " & r & "="
        For c = 2 To 5
            For Each k In Array(8, 9, 7, 10)
                s = s & IIf(w.Cells(r, c).Borders(k).LineStyle = -4142, "-", w.Cells(r, c).Borders(k).Weight)
            Next
            If c < 5 Then s = s & ","
        Next
    Next
    Edges = s
End Function

Function Formats() As String
    Dim w As Worksheet, k As Variant
    On Error Resume Next
    Set w = Filled()
    w.Range("D8").Value = "y"
    w.Rows("5:1048576").Interior.ColorIndex = 3: T Looks(w)
    w.Range("E6:E1048576").Font.Bold = True: T Looks(w)
    w.Range("C4:D1048576").Interior.ColorIndex = 4: T Looks(w)
    w.Range("A2:XFD1048576").Interior.ColorIndex = -4142: T Looks(w)
    Set w = Filled()
    w.Columns("C").Interior.ColorIndex = 4
    w.Rows("3").Interior.ColorIndex = 6
    w.Rows("5:1048576").Font.Bold = True: T Looks(w)
    w.Range("D2").Value = 1
    w.Range("C4:D1048576").ClearFormats: T Looks(w)
    Set w = Filled()
    w.Cells.Interior.ColorIndex = 5
    w.Rows("5:1048576").Interior.Pattern = -4142: T Looks(w)
    For Each k In Array("all", "around", 7, 8, 9, 10, 11, 12)
        Set w = Filled()
        If k = "all" Then
            w.Range("C5:D1048576").Borders.LineStyle = 1
        ElseIf k = "around" Then
            w.Range("C5:D1048576").BorderAround 1, 4
        Else
            w.Range("C5:D1048576").Borders(k).LineStyle = 1
        End If
        T k & Edges(w)
    Next
    Set w = Filled()
    w.Rows("5:1048576").Borders.LineStyle = 1: T Edges(w)
    w.Rows("7:1048576").Borders.LineStyle = -4142: T Edges(w)
    Formats = Done()
End Function

' Where the shapes of a list stand in its frame: it is laid out anew for every size its cells give it, and is not where it keeps its own.
Private Function Spread(s As Shape) As String
    With s.SmartArt.AllNodes(1).Shapes(1)
        Spread = Round(s.Width, 1) & " " & Round(s.Height, 1) & ": " & Round(.Width, 1) & " " & (.Height > 90)
    End With
End Function

Function Diagrams() As String
    Dim w As Worksheet, s As Shape, p As Variant, i As Long, n As Long
    On Error Resume Next
    For i = 1 To Application.SmartArtLayouts.Count
        If InStr(Application.SmartArtLayouts(i).Id, "layout/vList2") > 0 Then n = i
    Next
    For Each p In Array(1, 2, 3)
        Set w = Fresh()
        w.Columns.ColumnWidth = 10
        w.Rows.RowHeight = 15
        Set s = w.Shapes.AddSmartArt(Application.SmartArtLayouts(n), 20, 20, 300, 200)
        Do While s.SmartArt.AllNodes.Count > 3
            s.SmartArt.AllNodes(s.SmartArt.AllNodes.Count).Delete
        Loop
        For i = 1 To 3
            s.SmartArt.AllNodes(i).TextFrame2.TextRange.Text = "Node " & i
        Next
        s.Placement = p: T Spread(s)
        w.Columns(3).ColumnWidth = 30: T Spread(s)
        w.Rows(5).RowHeight = 170: T Spread(s)
        w.Columns(3).Insert: T Spread(s)
        w.Columns("C:D").Delete: T Spread(s)
        w.Columns(2).Hidden = True: T Spread(s)
        w.Columns(2).Hidden = False: T Spread(s)
        w.Rows("4:6").Hidden = True: T Spread(s)
        w.Rows("4:6").Hidden = False: T Spread(s)
        w.Range("C4:C6").Insert -4161: T Spread(s)
        w.StandardWidth = 14: T Spread(s)
    Next
    Diagrams = Done()
End Function

Function TextRules() As String
    Dim w As Worksheet, a As Range, t1 As Variant, k As Long, r As Long, s As String
    On Error Resume Next
    Set w = Fresh()
    Set a = w.Range("A1:A15")
    w.Range("A1").Value = True
    w.Range("A2").Value = False
    w.Range("A3").Formula = "=NA()"
    w.Range("A4").Formula = "=1/0"
    w.Range("A5").Value = 12
    w.Range("A6").Value = "TRUE?"
    w.Range("A7").Formula = "=""wahr"""
    w.Range("A9").Value = "a 12 b"
    w.Range("A10").Formula = "=""#N/A"""
    w.Range("A11").Formula = "=""#NV"""
    w.Range("A12").Value = 0.5
    w.Range("A12").NumberFormat = "0%"
    w.Range("A13").Formula = "="""""
    w.Range("A14").Formula = "=TRUE"
    w.Range("A15").Formula = "=""x""&TRUE"
    For Each t1 In Array("R", "TR", "WA", "1", "#", "N", "NV", "#N/A", "", "5", "%", "WAHR", "TRUE", "0", "*", "?", "~*")
        For k = 0 To 3
            a.FormatConditions.Delete
            a.FormatConditions.Add Type:=9, String:=t1, TextOperator:=k: Note
            a.FormatConditions(1).Interior.Color = 255: Note
            s = ""
            For r = 1 To 15
                s = s & IIf(w.Cells(r, 1).DisplayFormat.Interior.Color = 255, "x", ".")
            Next
            T t1 & " " & k & " " & s & " " & a.FormatConditions(1).Formula1
        Next
    Next
    TextRules = Done()
End Function
