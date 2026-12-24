' Each in a workbook of its own
' Macro sheets of Excel 4 again: what a name and a cell give that ask for something, how macros call each other, texts of cells and formulas, and what the functions say of a workbook, a sheet and a window.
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
    If text <> "" Then
        a = Split(text, "|")
        For i = 0 To UBound(a)
            s.Cells(i + 1, column).Formula = a(i)
        Next
        ThisWorkbook.Names.Add Name:=called, RefersTo:="=Mac!" & s.Cells(1, column).Address, MacroType:=kind
    End If
    Set Macro = s
End Function

' What a formula gives that is entered on a macro sheet, with the workbook's name as Book.
Private Sub Given(ByVal formula As String)
    Dim s As Object, v
    On Error Resume Next
    Set s = Macro("")
    s.Range("H1").Formula = formula
    If Err.Number <> 0 Then
        P "E" & Err.Number
        Err.Clear
        Exit Sub
    End If
    v = s.Range("H1").Value
    If VarType(v) = vbString Then v = Replace(v, ThisWorkbook.Name, "Book")
    P v
End Sub

Function ASheet() As String
    Dim s As Object
    On Error Resume Next
    Set s = ThisWorkbook.Sheets.Add(Type:=xlExcel4MacroSheet)
    P s.Name
    P ActiveWindow.DisplayFormulas
    P s.CodeName = ""
    P s.StandardWidth
    P ThisWorkbook.Excel4MacroSheets.Count
    P ThisWorkbook.Worksheets.Count
    P ActiveSheet.Name = s.Name
    s.Range("A1").Formula = "=RETURN(1)"
    P s.Range("A1").Value
    P s.Range("A1").Formula
    E
    ThisWorkbook.Names.Add Name:="One", RefersTo:="=" & s.Name & "!$A$1", MacroType:=1, Category:=2
    E
    P ThisWorkbook.Names("One").MacroType
    P ThisWorkbook.Names("One").Category
    E
    ThisWorkbook.Names.Add Name:="Two", RefersTo:="=" & s.Name & "!$A$1", MacroType:=2, ShortcutKey:="k"
    E
    P ThisWorkbook.Names("Two").MacroType
    P ThisWorkbook.Names("Two").ShortcutKey
    E
    ThisWorkbook.Names.Add Name:="Three", RefersTo:="=" & s.Name & "!$A$1"
    P ThisWorkbook.Names("Three").MacroType
    P Application.Run("Three")
    E
    P Application.Run(s.Name & "!R1C1")
    E
    P Application.Run(s.Name & "!One")
    E
    P Application.Run("'" & ThisWorkbook.Name & "'!One")
    E
    ASheet = Done
End Function

Function InNames() As String
    Dim w As Worksheet
    On Error Resume Next
    Set w = ThisWorkbook.Worksheets(1)
    w.Range("A1").Interior.ColorIndex = 6
    w.Range("A2").Value = "1+2*3"
    w.Range("A3").Value = "B1*2"
    w.Range("A4").Value = "R1C2*2"
    w.Range("B1").Value = 21
    ThisWorkbook.Names.Add Name:="Shade", RefersTo:="=GET.CELL(63,'" & w.Name & "'!$A$1)"
    E
    w.Range("C1").Formula = "=Shade"
    P w.Range("C1").Value
    ThisWorkbook.Names.Add Name:="Worth", RefersToR1C1:="=EVALUATE('" & w.Name & "'!RC[-2])"
    E
    w.Range("C2:C4").Formula = "=Worth"
    P w.Range("C2").Value
    P w.Range("C3").Value
    P w.Range("C4").Value
    ThisWorkbook.Names.Add Name:="Sheets4", RefersTo:="=GET.WORKBOOK(1)"
    w.Range("D1").Formula = "=INDEX(Sheets4,1)"
    P Replace(w.Range("D1").Value, ThisWorkbook.Name, "Book")
    w.Range("D2").Formula = "=COLUMNS(Sheets4)"
    P w.Range("D2").Value
    ThisWorkbook.Names.Add Name:="Written", RefersToR1C1:="=GET.FORMULA('" & w.Name & "'!RC[-1])"
    w.Range("D3").Formula = "=Written"
    P w.Range("D3").Value
    w.Range("A1").Interior.ColorIndex = 3
    P w.Range("C1").Value
    Application.Calculate
    P w.Range("C1").Value
    w.Range("C1").Calculate
    P w.Range("C1").Value
    w.Range("E1").Formula = "=GET.CELL(63,A1)"
    E
    P w.Range("E1").Formula
    InNames = Done
End Function

' Formulas entered one below the other from A1 on; those Excel does not take are noted.
Private Sub Entered(ByVal text As String, ByVal column As Long, ByVal called As String)
    Dim s As Object, a, i As Long
    Set s = Macro("")
    a = Split(text, "|")
    On Error Resume Next
    For i = 0 To UBound(a)
        s.Cells(i + 1, column).Formula = a(i)
        If Err.Number <> 0 Then
            Err.Clear
            P "refused: " & a(i)
        End If
    Next
    ThisWorkbook.Names.Add Name:=called, RefersTo:="=Mac!" & s.Cells(1, column).Address, MacroType:=2
    Err.Clear
End Sub

Function EachCell() As String
    Dim s As Object
    On Error Resume Next
    ThisWorkbook.Worksheets(1).Range("A1:B2").Value = 2
    ThisWorkbook.Worksheets(1).Range("B1").ClearContents
    Set s = Macro("")
    Entered "=ERROR(FALSE)|=SET.VALUE(C1,0)|=SET.VALUE(C2,"""")|=FOR.CELL(""one""," & ThisWorkbook.Worksheets(1).Name & "!A1:B2,TRUE)|=SET.VALUE(C1,C1+one)|=SET.VALUE(C2,C2&COLUMN(one)&ROW(one)&"" "")|=NEXT()|=RETURN(C1)", 1, "Go"
    P Application.Run("Go")
    E
    P s.Range("C1").Value
    P s.Range("C2").Value
    P s.Range("A4").Value
    P s.Range("A7").Value
    P ThisWorkbook.Names("one").RefersTo
    E
    P s.Names("one").RefersTo
    E
    EachCell = Done
End Function

Function Shaded() As String
    Dim w As Worksheet
    On Error Resume Next
    Set w = ThisWorkbook.Worksheets(1)
    w.Range("A1").Interior.ColorIndex = 6
    ThisWorkbook.Names.Add Name:="Shade", RefersToR1C1:="=GET.CELL(63,RC[-1])"
    E
    ThisWorkbook.Names.Add Name:="Shade2", RefersTo:="=GET.CELL(63," & w.Name & "!$A$1)"
    E
    ThisWorkbook.Names.Add Name:="Shade3", RefersToLocal:="=ZELLE.ZUORDNEN(63;" & w.Name & "!$A$1)"
    E
    w.Range("B1").Formula = "=Shade"
    w.Range("C1").Formula = "=Shade2"
    w.Range("D1").Formula = "=Shade3"
    P w.Range("B1").Value
    P w.Range("C1").Value
    P w.Range("D1").Value
    P ThisWorkbook.Names("Shade3").RefersTo
    P ThisWorkbook.Names("Shade3").RefersToLocal
    w.Range("A1").Interior.ColorIndex = 3
    P w.Range("B1").Value
    Application.Calculate
    P w.Range("B1").Value
    w.Range("B1").Calculate
    P w.Range("B1").Value
    w.Range("A1").Value = 1
    P w.Range("B1").Value
    P ThisWorkbook.Names("Shade").RefersTo
    P ThisWorkbook.Names("Shade").RefersToLocal
    P ThisWorkbook.Names("Shade").RefersToR1C1
    Shaded = Done
End Function

Function Passing() As String
    Dim s As Object, i As Long
    On Error Resume Next
    Set s = Macro("")
    Entered "=ARGUMENT(""a"",1)|=RETURN(a*2)", 2, "ByA"
    Entered "=ARGUMENT(""a"")|=RETURN(a)", 3, "ByB"
    Entered "=ARGUMENT(""a"")|=RETURN(5)", 4, "ByC"
    Entered "=RESULT(1)|=ARGUMENT(""num"",1)|=RETURN(num+1)", 5, "ByD"
    Entered "=ERROR(FALSE)|=ByA(4)|=ByB(4)|=ByC(4)|=ByD(4)|=RETURN(A4)", 1, "Go"
    P Application.Run("Go")
    E
    For i = 1 To 6
        P s.Cells(i, 1).Value
    Next
    P s.Range("B1").Value
    P s.Range("B2").Value
    P s.Range("C1").Value
    P Application.Run("ByA", 4)
    E
    P Application.Run("ByB", 4)
    P Application.Run("ByD", 4)
    P Application.ExecuteExcel4Macro("Mac!ByA(4)")
    E
    P Application.ExecuteExcel4Macro("ByA(4)")
    E
    Passing = Done
End Function

Function Assigned() As String
    Dim s As Object
    On Error Resume Next
    Set s = Macro("")
    s.Range("F1").Formula = "y=x*2"
    P s.Range("F1").Formula
    P s.Range("F1").HasFormula
    s.Range("F2").Formula = "=y=x*2"
    P s.Range("F2").Formula
    s.Range("F3").Value = "wide text=5"
    P s.Range("F3").Formula
    P s.Range("F3").HasFormula
    s.Range("F4").Value = "z=5"
    P s.Range("F4").Formula
    P s.Range("F4").HasFormula
    Assigned = Done
End Function

Function Callings() As String
    Dim s As Object, i As Long
    On Error Resume Next
    Set s = Macro("")
    Macro "=RESULT(1)|=ARGUMENT(""num"",1)|=RETURN(num*2)", 2, "Twice", 1
    Macro "=ERROR(FALSE)|=Twice(4)|=Mac!B1(5)|=Mac!Twice(6)|=RUN(Mac!B1)|=RUN(""Twice"")|=B1()|=Twice(Twice(2))+1|=RETURN(A2)", 1, "Go"
    P Application.Run("Go")
    E
    For i = 1 To 9
        P s.Cells(i, 1).Value
        P s.Cells(i, 1).Formula
    Next
    P s.Range("B2").Value
    P s.Range("B3").Value
    Callings = Done
End Function

Function CallNone() As String
    Dim s As Object, i As Long
    On Error Resume Next
    Set s = Macro("")
    Macro "=SET.VALUE(D1,D1+1)|=RETURN(D1)", 2, "More", 1
    s.Range("D1").Value = 5
    Macro "=ERROR(FALSE)|=More()|=More()|=D1|=RETURN(A2&"" ""&A3)", 1, "Go"
    P Application.Run("Go")
    E
    For i = 1 To 4
        P s.Cells(i, 1).Value
    Next
    P s.Range("D1").Value
    CallNone = Done
End Function

Function TextRefs() As String
    ThisWorkbook.Worksheets(1).Range("C2").Value = 77
    Macro ""
    Given "=TEXTREF(""R2C3"")"
    Given "=TEXTREF(""" & ThisWorkbook.Worksheets(1).Name & "!R2C3"")"
    Given "=TEXTREF(""" & ThisWorkbook.Worksheets(1).Name & "!C2"",TRUE)"
    Given "=TEXTREF(""" & ThisWorkbook.Worksheets(1).Name & "!Z2S3"")"
    TextRefs = Done
End Function

Function RefTexts() As String
    Macro ""
    Given "=REFTEXT(C2)"
    Given "=REFTEXT(C2,TRUE)"
    Given "=REFTEXT(C2:D5)"
    Given "=REFTEXT(" & ThisWorkbook.Worksheets(1).Name & "!C2:D5,TRUE)"
    Given "=RELREF(C3,A1)"
    Given "=RELREF(C3:D4,D3)"
    Given "=ABSREF(""R[1]C[1]"",G1)"
    Given "=ABSREF(""Z(1)S(1)"",G1)"
    RefTexts = Done
End Function

Function Worths() As String
    Dim s As Object
    Set s = Macro("")
    s.Range("C1").Formula = "=1+B2"
    s.Range("C2").Value = 1.5
    s.Range("C3").Value = "text"
    Given "=GET.FORMULA(C1)"
    Given "=GET.FORMULA(C2)"
    Given "=GET.FORMULA(C3)"
    Given "=GET.FORMULA(C4)"
    Given "=DEREF(C2)"
    Given "=DEREF(C4)"
    Given "=EVALUATE(""1+2"")"
    Given "=EVALUATE(""Mac!C2*2"")"
    Given "=EVALUATE(""Mac!R2C3*2"")"
    Given "=GET.NOTE(C2)"
    Worths = Done
End Function

Function OfNames() As String
    Macro "=RETURN(1)"
    ThisWorkbook.Names.Add "Rate", "=0.5"
    Given "=GET.DEF(""Mac!R1C1"")"
    Given "=GET.DEF(""0.5"")"
    Given "=GET.DEF(""0,5"")"
    Given "=GET.NAME(""Rate"")"
    Given "=GET.NAME(""Go"")"
    Given "=GET.NAME(""!Rate"")"
    Given "=INDEX(NAMES(),1)"
    Given "=COLUMNS(NAMES())"
    OfNames = Done
End Function

Function OfWorkbooks() As String
    Dim i As Long
    Macro ""
    ' What names users and says how the file was sent stays unasked.
    For i = 1 To 38
        Select Case i
            Case 1, 3, 4, 5, 14 To 17, 23, 24, 36 To 38
                P i
                Given "=GET.WORKBOOK(" & i & ")"
        End Select
    Next
    OfWorkbooks = Done
End Function

Function OfDocuments() As String
    Dim i As Long
    Macro ""
    ThisWorkbook.Worksheets(1).Range("B2:C5").Value = 1
    ' 2 is a folder, 36 says who has the file: both stay unasked.
    For i = 1 To 88
        If i <> 2 And i <> 36 Then
            P i
            Given "=GET.DOCUMENT(" & i & ",""" & ThisWorkbook.Worksheets(1).Name & """)"
        End If
    Next
    OfDocuments = Done
End Function

Function OfWindows() As String
    Dim i As Long
    Macro ""
    For i = 7 To 31
        P i
        Given "=GET.WINDOW(" & i & ")"
    Next
    OfWindows = Done
End Function

Function OfWorkspaces() As String
    Dim i As Long
    Macro ""
    ' What says something of the computer and of its user stays unasked.
    For i = 1 To 54
        Select Case i
            Case 1, 4 To 10, 25, 28, 29, 31, 36, 38 To 40, 42, 43, 45 To 47, 50 To 54
                P i
                Given "=GET.WORKSPACE(" & i & ")"
        End Select
    Next
    OfWorkspaces = Done
End Function
