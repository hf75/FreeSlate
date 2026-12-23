' Compiled one by one: what the compiler says to members of Excel's objects.
'== UnknownOfApplication
Public Function UnknownOfApplication() As String
    On Error Resume Next
    Application.NoSuchThing = 1
    P 0
    UnknownOfApplication = Done()
End Function
'== UnknownOfWorkbook
Public Function UnknownOfWorkbook() As String
    On Error Resume Next
    ActiveWorkbook.NoSuchThing = 1
    P 0
    P ActiveWorkbook.NoSuchThing("x")
    P 0
    UnknownOfWorkbook = Done()
End Function
'== UnknownOfThisWorkbook
Public Function UnknownOfThisWorkbook() As String
    On Error Resume Next
    ThisWorkbook.NoSuchThing = 1
    P 0
    UnknownOfThisWorkbook = Done()
End Function
'== UnknownOfCodeName
Public Function UnknownOfCodeName() As String
    On Error Resume Next
    Sheet1.NoSuchThing = 1
    P 0
    UnknownOfCodeName = Done()
End Function
'== UnknownOfWorksheet
Public Function UnknownOfWorksheet() As String
    Dim w As Worksheet
    On Error Resume Next
    Set w = Sheet1
    w.NoSuchThing = 1
    P 0
    UnknownOfWorksheet = Done()
End Function
'== UnknownOfChart
Public Function UnknownOfChart() As String
    Dim c As Chart
    On Error Resume Next
    c.NoSuchThing = 1
    P 0
    UnknownOfChart = Done()
End Function
'== UnknownOfRange
Public Function UnknownOfRange() As String
    On Error Resume Next
    Range("A1").NoSuchThing = 1
    P 0
    UnknownOfRange = Done()
End Function
'== UnknownOfFont
Public Function UnknownOfFont() As String
    On Error Resume Next
    Range("A1").Font.NoSuchThing = 1
    P 0
    UnknownOfFont = Done()
End Function
'== UnknownOfWindow
Public Function UnknownOfWindow() As String
    On Error Resume Next
    ActiveWindow.NoSuchThing = 1
    P 0
    UnknownOfWindow = Done()
End Function
'== UnknownOfWorkbooks
Public Function UnknownOfWorkbooks() As String
    On Error Resume Next
    Workbooks.NoSuchThing = 1
    P 0
    UnknownOfWorkbooks = Done()
End Function
'== UnknownOfSheets
Public Function UnknownOfSheets() As String
    On Error Resume Next
    Sheets.NoSuchThing = 1
    P 0
    UnknownOfSheets = Done()
End Function
'== UnknownOfFunctions
Public Function UnknownOfFunctions() As String
    On Error Resume Next
    P WorksheetFunction.NoSuchThing(1)
    P 0
    UnknownOfFunctions = Done()
End Function
'== UnknownOfShape
Public Function UnknownOfShape() As String
    Dim s As Shape
    On Error Resume Next
    s.NoSuchThing = 1
    P 0
    UnknownOfShape = Done()
End Function
'== UnknownOfNames
Public Function UnknownOfNames() As String
    On Error Resume Next
    ThisWorkbook.Names.NoSuchThing = 1
    P 0
    UnknownOfNames = Done()
End Function
'== UnknownOfFill
Public Function UnknownOfFill() As String
    Dim f As FillFormat
    On Error Resume Next
    f.NoSuchThing = 1
    P 0
    UnknownOfFill = Done()
End Function
'== UnknownOfCommandBar
Public Function UnknownOfCommandBar() As String
    Dim c As CommandBar
    On Error Resume Next
    c.NoSuchThing = 1
    P 0
    UnknownOfCommandBar = Done()
End Function
'== UnknownOfBarControl
Public Function UnknownOfBarControl() As String
    Dim c As CommandBarControl
    On Error Resume Next
    c.FaceId = 1
    P 0
    UnknownOfBarControl = Done()
End Function
'== UnknownOfBarButton
Public Function UnknownOfBarButton() As String
    Dim c As CommandBarButton
    On Error Resume Next
    c.NoSuchThing = 1
    P 0
    UnknownOfBarButton = Done()
End Function
'== UnknownOfPivotTable
Public Function UnknownOfPivotTable() As String
    Dim t As PivotTable
    On Error Resume Next
    t.NoSuchThing = 1
    P 0
    UnknownOfPivotTable = Done()
End Function
'== UnknownOfListObject
Public Function UnknownOfListObject() As String
    Dim t As ListObject
    On Error Resume Next
    t.NoSuchThing = 1
    P 0
    UnknownOfListObject = Done()
End Function
'== UnknownBracket
Public Function UnknownBracket() As String
    On Error Resume Next
    [A1].NoSuchThing = 1
    P 0
    [A1] = 5
    P [A1].Value
    UnknownBracket = Done()
End Function
'== UnknownLate
Public Function UnknownLate() As String
    On Error Resume Next
    ActiveSheet.NoSuchThing = 1
    P 0
    Sheets(1).NoSuchThing = 1
    P 0
    Selection.NoSuchThing = 1
    P 0
    Worksheets(1).Range("A1").NoSuchThing = 1
    P 0
    UnknownLate = Done()
End Function
'== FunctionsOfApplication
Public Function FunctionsOfApplication() As String
    On Error Resume Next
    P Application.Sum(1, 2, 3)
    P Application.Max(1, 7, 3)
    P Application.VLookup(1, Range("A1:B2"), 2, False)
    P Application.CountA(Range("A1"))
    P Application.WorksheetFunction.Sum(1, 2)
    P Application.NoSuchFunction(1, 2)
    P 0
    FunctionsOfApplication = Done()
End Function
'== ReadOnlyEarly
Public Function ReadOnlyEarly() As String
    On Error Resume Next
    ActiveWorkbook.Name = "x"
    P 0
    ReadOnlyEarly = Done()
End Function
'== ReadOnlyLate
Public Function ReadOnlyLate() As String
    On Error Resume Next
    ActiveSheet.Index = 2
    P 0
    ActiveSheet.UsedRange = 2
    P 0
    ReadOnlyLate = Done()
End Function
'== ReadOnlyRange
Public Function ReadOnlyRange() As String
    On Error Resume Next
    Range("A1").Text = "x"
    P 0
    ReadOnlyRange = Done()
End Function
'== DefaultOfObject
Public Function DefaultOfObject() As String
    On Error Resume Next
    ActiveCell = 5
    P Range("A1").Value
    Sheet1.Cells(2, 1) = 6
    P Sheet1.Cells(2, 1)
    Range("A3") = Range("A1") + Range("A2")
    P Range("A3")
    Sheet1.Range("B1:B2") = 3
    P Sheet1.Range("B2")
    DefaultOfObject = Done()
End Function
'== DefaultMissing
Public Function DefaultMissing() As String
    P Sheets & ""
    DefaultMissing = Done()
End Function
'== DefaultOfWindow
Public Function DefaultOfWindow() As String
    P ActiveWindow & ""
    DefaultOfWindow = Done()
End Function
'== DefaultOfFont
Public Function DefaultOfFont() As String
    P Range("A1").Font & ""
    DefaultOfFont = Done()
End Function
'== DefaultOfSheet
Public Function DefaultOfSheet() As String
    P Sheet1 & ""
    DefaultOfSheet = Done()
End Function
'== DefaultOfName
Public Function DefaultOfName() As String
    Dim n As Name
    Set n = ThisWorkbook.Names.Add("place", "=Sheet1!$A$1")
    P n & ""
    P n
    n.Delete
    DefaultOfName = Done()
End Function
'== TooManyArguments
Public Function TooManyArguments() As String
    P Range("A1").Value(1, 1)
    TooManyArguments = Done()
End Function
'== NamedWrongEarly
Public Function NamedWrongEarly() As String
    P Range("A1").Find(Whatever:=1) Is Nothing
    NamedWrongEarly = Done()
End Function
'== NamedWrongLate
Public Function NamedWrongLate() As String
    On Error Resume Next
    ActiveSheet.Range("A1").Find Whatever:=1
    P 0
    ActiveSheet.Range("A1").Find
    P 0
    NamedWrongLate = Done()
End Function
'== MissingEarly
Public Function MissingEarly() As String
    Range.Value = 1
    MissingEarly = Done()
End Function
'== NewWorkbook
Public Function NewWorkbook() As String
    Dim w As Workbook
    Set w = New Workbook
    NewWorkbook = Done()
End Function
'== NewRange
Public Function NewRange() As String
    Dim w As Range
    Set w = New Range
    NewRange = Done()
End Function
'== NewWorksheet
Public Function NewWorksheet() As String
    Dim w As Worksheet
    Set w = New Worksheet
    NewWorksheet = Done()
End Function
'== ValAsVariable
Public Function ValAsVariable() As String
    val = Range("A1")
    P val
    ValAsVariable = Done()
End Function
'== ValAsArgument
Public Function ValAsArgument() As String
    x = Range("A1")
    P (val)
    ValAsArgument = Done()
End Function
'== NameAsVariable
Public Function NameAsVariable() As String
    ThisWorkbook.Names.Add "place", "=Sheet1!$A$1"
    For Each Name In ThisWorkbook.Names
        P Name.Name
        Name.Delete
    Next
    P ThisWorkbook.Names.Count
    NameAsVariable = Done()
End Function
'== RedimUnknown
Public Function RedimUnknown() As String
    Dim n As Long
    n = 3
    ReDim labels(1 To n, 1 To 1)
    P UBound(labels, 1) & UBound(labels, 2)
    ReDim theLabels(1 To n, 1 To 2) As String
    P UBound(theLabels, 1) & UBound(theLabels, 2)
    RedimUnknown = Done()
End Function
'== RedimTyped
Public Function RedimTyped() As String
    Dim labels() As Variant, theNumber
    theNumber = 3
    ReDim labels(1 To theNumber, 1 To 1)
    P UBound(labels, 1) & UBound(labels, 2)
    RedimTyped = Done()
End Function
'== BytesOfText
Public Function BytesOfText() As String
    Dim b() As Byte, s As String
    s = "abc"
    b = s
    P UBound(b)
    s = b
    P s
    BytesOfText = Done()
End Function
'== SetMissing
Public Function SetMissing() As String
    Dim r As Range
    On Error Resume Next
    r = Range("A1")
    P 0
    r = 5
    P 0
    SetMissing = Done()
End Function
'== TypesByName
Public Function TypesByName() As String
    Dim a As Excel.Range, b As Excel.XlDirection, c As Office.MsoTriState, d As XlFileFormat
    Set a = Excel.Range("A1")
    P a.Address
    b = Excel.xlUp
    P b
    P Excel.XlDirection.xlDown
    P XlDirection.xlToLeft
    P Excel.Application.Name
    P Excel.WorksheetFunction.Max(1, 2)
    c = msoTrue
    P c
    d = xlCSV
    P d
    P TypeName(d)
    TypesByName = Done()
End Function
'== TypeOfAll
Public Function TypeOfAll() As String
    Dim o As Object
    Set o = Sheet1
    P TypeOf o Is Worksheet
    P TypeOf o Is Chart
    P TypeOf o Is Object
    Set o = ThisWorkbook
    P TypeOf o Is Workbook
    P TypeOf o Is Excel.Workbook
    P TypeOf Selection Is Range
    P TypeOf ActiveCell Is Range
    P TypeOf Range("A1").Font Is Font
    P TypeOf Sheet1 Is Worksheet
    P TypeOf Application Is Application
    TypeOfAll = Done()
End Function
'== WithObjects
Public Function WithObjects() As String
    Dim i As Integer
    With Worksheets("Sheet1").Range("B2")
        .Value = 4
        .Offset(1).Value = .Value + 1
        With .Offset(2)
            .Formula = "=B2+B3"
            P .Value
        End With
        P .Address
    End With
    For i = 1 To 3
        Cells(i, 3) = i
    Next i
    P Application.Sum(Range("C1:C3"))
    P Application.WorksheetFunction.Average(Range("C1:C3"))
    WithObjects = Done()
End Function
