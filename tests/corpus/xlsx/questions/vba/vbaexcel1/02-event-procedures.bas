' What procedures of events may do: change cells themselves, cancel, stop with errors, be called by name.
'== Listener class
Option Explicit
Public WithEvents app As Application
Public WithEvents own As Workbook
Public WithEvents sheet As Worksheet
Public mark As String

Private Sub app_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Note mark & " app " & Target.Address(0, 0)
End Sub

Private Sub own_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Note mark & " own " & Target.Address(0, 0)
End Sub

Private Sub sheet_Change(ByVal Target As Range)
    Note mark & " sheet " & Target.Address(0, 0)
End Sub

'== ThisWorkbook
Option Explicit
Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Note "book " & Target.Address(0, 0) & " of " & TypeName(Sh)
End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    Note "before save " & SaveAsUI & Cancel
    Cancel = stopIt
End Sub

Private Sub Workbook_AfterSave(ByVal Success As Boolean)
    Note "after save " & Success
End Sub

'== Sheet1
Option Explicit
Public counter As Long

Private Sub Worksheet_Change(ByVal Target As Range)
    Note "sheet " & Target.Address(0, 0)
    Select Case what
        Case "again"
            If Target.Row < 4 Then Target.Offset(1, 0).Value = Target.Row + 1
        Case "quiet"
            Application.EnableEvents = False
            Target.Offset(1, 0).Value = 1
            Application.EnableEvents = True
        Case "upper"
            Application.EnableEvents = False
            Target.Value = UCase$(Target.Value)
            Application.EnableEvents = True
        Case "me"
            Note Me.Name & " " & (Me Is Sheet1) & " " & (Target.Worksheet Is Me) & " " & (Target.Parent Is Me)
        Case "intersect"
            If Intersect(Target, Me.Range("B1:B3")) Is Nothing Then Note "outside" Else Note Intersect(Target, Me.Range("B1:B3")).Address
        Case "unqualified"
            Range("E1").Select
            Note Range("A1").Parent.Name & " " & ActiveSheet.Name & " " & ActiveCell.Address
        Case "select"
            Note Selection.Address & " " & ActiveCell.Address
        Case "error"
            Err.Raise 1000, , "stop"
    End Select
    Note "end " & Target.Address(0, 0)
End Sub

Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    Note "selection " & Target.Address(0, 0)
    If what = "back" And Target.Column > 2 Then Range("A1").Select
End Sub

Public Sub Worksheet_Calculate()
    If what = "calculate" Then Note "calculate " & Range("B1").Value
End Sub

Public Function Doubled(ByVal x As Double) As Double
    counter = counter + 1
    Doubled = 2 * x
End Function

'== Module1
Option Explicit
Public what As String, stopIt As Boolean
Private notes As String
Private first As Listener, second As Listener

Public Sub Note(ByVal text As String)
    notes = notes & text & vbLf
End Sub

Private Function Noted() As String
    Noted = notes
    If Len(notes) = 0 Then Noted = "nothing"
    notes = ""
    what = ""
    Set first = Nothing
    Set second = Nothing
End Function

Private Sub Begin(ByVal how As String)
    Application.EnableEvents = False
    ThisWorkbook.Activate
    Sheet1.Activate
    Sheet1.Cells.Clear
    Sheet1.Range("A1").Select
    what = how
    notes = ""
    Application.EnableEvents = True
End Sub

Public Function ChangesItself() As String
    Begin "again"
    Sheet1.Range("A1").Value = 1
    ChangesItself = Noted() & Sheet1.Range("A2").Value & Sheet1.Range("A3").Value & Sheet1.Range("A4").Value & Sheet1.Range("A5").Value
End Function

Public Function ChangesQuietly() As String
    Begin "quiet"
    Sheet1.Range("A1").Value = 1
    ChangesQuietly = Noted() & Sheet1.Range("A2").Value
End Function

Public Function MakesUpperCase() As String
    Begin "upper"
    Sheet1.Range("C5").Value = "abc"
    MakesUpperCase = Noted() & Sheet1.Range("C5").Value
End Function

Public Function KnowsItself() As String
    Begin "me"
    Sheet1.Range("C5").Value = "abc"
    KnowsItself = Noted()
End Function

Public Function LooksWhere() As String
    Begin "intersect"
    Sheet1.Range("A1:C2").Value = 3
    Sheet1.Range("D7").Value = 3
    LooksWhere = Noted()
End Function

Public Function UnqualifiedNames() As String
    Dim other As Worksheet
    Begin "unqualified"
    Sheet1.Range("C5").Value = "abc"
    UnqualifiedNames = Noted()
End Function

Public Function SelectedMeanwhile() As String
    Begin "select"
    Sheet1.Range("C5").Value = "abc"
    SelectedMeanwhile = Noted()
End Function

Public Function StopsWithError() As String
    Begin "error"
    On Error Resume Next
    Sheet1.Range("C5").Value = "abc"
    Note "error " & Err.Number & " " & Err.Description
    StopsWithError = Noted() & Sheet1.Range("C5").Value
End Function

Public Function SelectsAgain() As String
    Begin "back"
    Sheet1.Range("C5").Select
    SelectsAgain = Noted() & ActiveCell.Address
End Function

Public Function ListenersInOrder() As String
    Begin ""
    Set second = New Listener
    second.mark = "second"
    Set first = New Listener
    first.mark = "first"
    Set first.app = Application
    Set second.app = Application
    Set second.own = ThisWorkbook
    Set first.own = ThisWorkbook
    Set second.sheet = Sheet1
    Set first.sheet = Worksheets(1)
    Sheet1.Range("C5").Value = 1
    ListenersInOrder = Noted()
End Function

Public Function ListenerGone() As String
    Begin ""
    Set first = New Listener
    first.mark = "first"
    Set first.sheet = Sheet1
    Sheet1.Range("C5").Value = 1
    Set first.sheet = Nothing
    Sheet1.Range("C6").Value = 1
    Set first.sheet = Sheet1
    Set first = Nothing
    Sheet1.Range("C7").Value = 1
    ListenerGone = Noted()
End Function

Public Function CalculatedValue() As String
    Begin "calculate"
    Application.EnableEvents = False
    Sheet1.Range("B1").Formula = "=A1*2"
    Application.EnableEvents = True
    Sheet1.Range("A1").Value = 21
    CalculatedValue = Noted()
End Function

Public Function CalledByName() As String
    Begin "calculate"
    Sheet1.Range("B1").Value = 7
    Sheet1.Worksheet_Calculate
    CalledByName = Noted()
End Function

Public Function OwnMembers() As String
    Begin ""
    Sheet1.counter = 0
    OwnMembers = Sheet1.Doubled(4) & " " & Sheet1.counter & " " & CallByName(Sheet1, "Doubled", VbMethod, 5) & " " & Sheet1.counter & " " & Worksheets("Sheet1").Doubled(1)
End Function

Public Function SaveStopped() As String
    Begin ""
    stopIt = True
    ThisWorkbook.Save
    stopIt = False
    SaveStopped = Noted() & ThisWorkbook.Saved
End Function

Public Function CodeNames() As String
    Begin ""
    CodeNames = Sheet1.CodeName & " " & ThisWorkbook.CodeName & " " & TypeName(Sheet1) & " " & TypeName(ThisWorkbook) & " " & Sheet1.Index
End Function
