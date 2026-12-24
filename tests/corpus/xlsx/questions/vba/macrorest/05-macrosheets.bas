' Each in a workbook of its own
' Macro sheets of Excel 4, written here cell by cell and run: whether Excel runs them with the settings it has, how a macro goes on, and what its functions give. Errors show no dialog: ERROR(FALSE) stands first.
Option Explicit

Private Sub E()
    If Err.Number <> 0 Then P "E" & Err.Number
    Err.Clear
End Sub

' A macro sheet with formulas one below the other, and a name for the first.
Private Function Macro(ByVal text As String, Optional ByVal column As Long = 1, Optional ByVal called As String = "Go", Optional ByVal kind As Long = 2) As Object
    Dim s As Object, a, i As Long, o As Object
    For Each o In ThisWorkbook.Sheets
        If o.Name = "Mac" Then Set s = o
    Next
    If s Is Nothing Then
        Set s = ThisWorkbook.Sheets.Add(Type:=xlExcel4MacroSheet)
        s.Name = "Mac"
    End If
    a = Split(text, "|")
    For i = 0 To UBound(a)
        s.Cells(i + 1, column).Formula = a(i)
    Next
    ThisWorkbook.Names.Add Name:=called, RefersTo:="=Mac!" & s.Cells(1, column).Address, MacroType:=kind
    Set Macro = s
End Function

Private Sub Values(s As Object, ByVal n As Long, Optional ByVal column As Long = 1)
    Dim i As Long
    For i = 1 To n
        P s.Cells(i, column).Value
    Next
End Sub

Function Runs() As String
    Dim s As Object
    On Error Resume Next
    Set s = Macro("=ERROR(FALSE)|=1+1|=SET.VALUE(C1,A2*3)|=RETURN(C1+1)")
    E
    P s.Type
    P TypeName(s)
    P Application.Run("Go")
    E
    Values s, 4
    P s.Range("C1").Value
    Runs = Done
End Function

Function Branches() As String
    Dim s As Object
    On Error Resume Next
    Set s = Macro("=ERROR(FALSE)|=SET.VALUE(C1,0)|=IF(C1>2)|=SET.VALUE(C2,""big"")|=ELSE.IF(C1=0)|=SET.VALUE(C2,""none"")|=ELSE()|=SET.VALUE(C2,""small"")|=END.IF()|=IF(C1=0,GOTO(A12))|=SET.VALUE(C3,""passed"")|=SET.VALUE(C4,IF(C1=0,""x"",""y""))|=RETURN(C2)")
    P Application.Run("Go")
    E
    P s.Range("C2").Value
    P s.Range("C3").Value
    P s.Range("C4").Value
    Values s, 13
    Branches = Done
End Function

Function Loops() As String
    Dim s As Object
    On Error Resume Next
    Set s = Macro("=ERROR(FALSE)|=SET.VALUE(C1,0)|=FOR(""i"",1,10,3)|=SET.VALUE(C1,C1+i)|=NEXT()|=WHILE(C1<30)|=SET.VALUE(C1,C1+5)|=IF(C1>27)|=BREAK()|=END.IF()|=NEXT()|=RETURN(C1&"" ""&i)")
    P Application.Run("Go")
    E
    Values s, 12
    P ThisWorkbook.Names("i").RefersTo
    E
    P s.Names("i").RefersTo
    E
    P ThisWorkbook.Names.Count
    Loops = Done
End Function

Function EachCell() As String
    Dim s As Object
    On Error Resume Next
    ThisWorkbook.Worksheets(1).Range("A1:B2").Value = 2
    ThisWorkbook.Worksheets(1).Range("B1").ClearContents
    Set s = Macro("=ERROR(FALSE)|=SET.VALUE(C1,0)|=SET.VALUE(C2,"""")|=FOR.CELL(""one"",'" & ThisWorkbook.Worksheets(1).Name & "'!A1:B2,TRUE)|=SET.VALUE(C1,C1+one)|=SET.VALUE(C2,C2&REFTEXT(one,TRUE)&"" "")|=NEXT()|=RETURN(C1)")
    P Application.Run("Go")
    E
    P Replace(s.Range("C2").Value, ThisWorkbook.Name, "Book")
    EachCell = Done
End Function

Function Arguments() As String
    Dim s As Object, w As Worksheet
    On Error Resume Next
    Set s = Macro("=RESULT(3)|=ARGUMENT(""a"")|=ARGUMENT(""b"",1)|=RETURN(a*b)", 1, "Mult", 1)
    Set w = ThisWorkbook.Worksheets(1)
    P Application.Run("Mult", 3, 4)
    E
    w.Range("A1").Value = 5
    w.Range("B1").Formula = "=Mult(A1,6)"
    P w.Range("B1").Value
    P w.Range("B1").Formula
    w.Range("A1").Value = 7
    P w.Range("B1").Value
    w.Range("B2").Formula = "=Mult(A1)"
    P w.Range("B2").Value
    w.Range("B3").Formula = "=Mult(""x"",2)"
    P w.Range("B3").Value
    Arguments = Done
End Function

Function Calls() As String
    Dim s As Object
    On Error Resume Next
    Set s = Macro("=ERROR(FALSE)|=Twice(4)|=Mac!B1(5)|=RETURN(A2&"" ""&A3)")
    Macro "=ARGUMENT(""num"",1)|=RETURN(num*2)", 2, "Twice", 1
    s.Range("A2").Formula = "=Twice(4)"
    P Application.Run("Go")
    E
    Values s, 4
    Calls = Done
End Function

Function Halts() As String
    Dim s As Object
    On Error Resume Next
    Set s = Macro("=ERROR(FALSE)|=SET.VALUE(C1,1)|=Inner()|=SET.VALUE(C1,2)|=RETURN(9)")
    Macro "=HALT()|=RETURN(1)", 2, "Inner"
    s.Range("A3").Formula = "=Inner()"
    P Application.Run("Go")
    E
    P s.Range("C1").Value
    Halts = Done
End Function

Function Names4() As String
    Dim s As Object
    On Error Resume Next
    Set s = Macro("=ERROR(FALSE)|=SET.NAME(""x"",5)|=SET.NAME(""r"",C1:C2)|=SET.VALUE(C1,x+1)|=SET.VALUE(r,x)|x|y=x*2|=SET.NAME(""x"")|=RETURN(GET.NAME(""!r""))")
    P Application.Run("Go")
    E
    Values s, 9
    P s.Range("C1").Value
    P s.Range("C2").Value
    Names4 = Done
End Function

Function Commands() As String
    Dim s As Object, w As Worksheet
    On Error Resume Next
    Set w = ThisWorkbook.Worksheets(1)
    Set s = Macro("=ERROR(FALSE)|=WORKBOOK.ACTIVATE(""" & w.Name & """)|=SELECT(!B2:C3)|=FORMULA(5)|=FORMULA(""=R[-1]C+1"",!B3)|=FORMULA.FILL(""=ROW()"",!D1:D3)|=SELECT(!B2)|=FORMAT.NUMBER(""0.00"")|=FORMAT.FONT(""Arial"",12,TRUE,TRUE)|=COPY()|=SELECT(!F5)|=PASTE()|=CANCEL.COPY()|=SELECT(""R1C6"")|=FORMULA(REFTEXT(ACTIVE.CELL()))|=COLUMN.WIDTH(20)|=ROW.HEIGHT(30)|=CLEAR(3)|=RETURN(GET.CELL(5,!F5))")
    P Application.Run("Go")
    E
    P w.Range("B2").Value
    P w.Range("B3").Formula
    P w.Range("D3").Value
    P w.Range("B2").Text
    P w.Range("B2").Font.Name & w.Range("B2").Font.Size & w.Range("B2").Font.Bold & w.Range("B2").Font.Italic
    P w.Range("F5").NumberFormat
    P w.Range("F1").Value
    P w.Range("F1").ColumnWidth
    P w.Range("F1").RowHeight
    Values s, 19
    Commands = Done
End Function

Function Asked() As String
    Dim s As Object, w As Worksheet, i As Long
    On Error Resume Next
    Set w = ThisWorkbook.Worksheets(1)
    w.Range("B2").Value = 1.5
    w.Range("B2").NumberFormat = "0.00"
    w.Range("B2").HorizontalAlignment = xlCenter
    w.Range("B2").Borders(xlEdgeLeft).LineStyle = xlContinuous
    Set s = Macro("=ERROR(FALSE)|=RETURN(1)")
    For i = 1 To 66
        s.Cells(i, 2).Formula = "=GET.CELL(" & i & ",'" & w.Name & "'!B2)"
    Next
    For i = 1 To 66
        If i <> 1 And i <> 62 And i <> 66 And i <> 32 Then P i & " " & Show(s.Cells(i, 2).Value)
    Next
    Asked = Done
End Function

Function NoReturn() As String
    Dim s As Object
    On Error Resume Next
    Set s = Macro("=ERROR(FALSE)|=SET.VALUE(C1,1)||text|=SET.VALUE(C2,C1+1)|=RETURN()")
    P Application.Run("Go")
    E
    P s.Range("C2").Value
    P s.Range("A3").Value
    P s.Range("A4").Value
    Set s = Macro("=ERROR(FALSE)|=1/0|=SET.VALUE(C3,ISERROR(A2))|=RETURN(A2)")
    P Application.Run("Go")
    E
    P s.Range("C3").Value
    NoReturn = Done
End Function
