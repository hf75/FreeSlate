' What runs later: at a time, by a key, when a sheet is activated; and procedures with names Excel knows.
'== Module1
Option Explicit
Private notes As String

Public Sub Note(ByVal text As String)
    notes = notes & text & ";"
End Sub

Private Function Noted() As String
    Noted = notes
    If Len(notes) = 0 Then Noted = "nothing"
    notes = ""
End Function

Public Sub Later()
    Note "later"
End Sub

Public Sub LaterStill()
    Note "still"
End Sub

Public Sub LaterWith(ByVal n As Long)
    Note "with" & n
End Sub

Public Sub Activated()
    Note "activated " & ActiveSheet.Name
End Sub

Public Sub Deactivated()
    Note "deactivated " & ActiveSheet.Name
End Sub

Public Sub Entered()
    Note "entered"
End Sub

Public Sub CalculatedNow()
    Note "calculated"
End Sub

Public Sub Auto_Open()
    Note "auto open"
End Sub

Public Sub Auto_Close()
    Note "auto close"
End Sub

Public Function OpenedAtFirst() As String
    OpenedAtFirst = Noted()
End Function

Public Function Scheduled() As String
    Application.OnTime Now, "Later"
    Application.OnTime Now, "LaterStill"
    Application.OnTime EarliestTime:=Now - 1, Procedure:="'LaterWith 5'"
    Application.OnTime Now + TimeSerial(5, 0, 0), "Later"
    DoEvents
    Scheduled = Noted()
End Function

Public Function ScheduledSeen() As String
    ScheduledSeen = Noted()
End Function

Public Function Unscheduled() As String
    Dim t As Date
    On Error Resume Next
    t = Now + TimeSerial(3, 0, 0)
    Application.OnTime t, "Later"
    P 0
    Application.OnTime t, "Later", , False
    P 0
    Application.OnTime t, "Later", , False
    P 0
    Application.OnTime t, "NoSuchMacro"
    P 0
    Application.OnTime t, "NoSuchMacro", Schedule:=False
    P 0
    Application.OnTime "x", "Later"
    P 0
    Unscheduled = Done()
End Function

Public Function SheetsActivated() As String
    Dim w As Worksheet
    On Error Resume Next
    notes = ""
    Set w = Worksheets.Add(After:=Sheet1)
    w.Name = "Other"
    Sheet1.Activate
    w.OnSheetActivate = "Activated"
    P Mid(w.OnSheetActivate, InStrRev(w.OnSheetActivate, "!"))
    w.OnSheetDeactivate = "Deactivated"
    w.Activate
    Sheet1.Activate
    P Noted()
    Application.OnSheetActivate = "Activated"
    P Mid(Application.OnSheetActivate, InStrRev(Application.OnSheetActivate, "!"))
    w.Activate
    Sheet1.Activate
    P Noted()
    Application.OnSheetActivate = ""
    ThisWorkbook.OnSheetActivate = "Activated"
    w.Activate
    Sheet1.Activate
    P Noted()
    ThisWorkbook.OnSheetActivate = ""
    Sheet1.OnEntry = "Entered"
    P Mid(Sheet1.OnEntry, InStrRev(Sheet1.OnEntry, "!"))
    Range("A1").Value = 5
    P Noted()
    Sheet1.OnEntry = ""
    Sheet1.OnCalculate = "CalculatedNow"
    Range("B1").Formula = "=A1*2"
    Range("A1").Value = 6
    P Noted()
    Sheet1.OnCalculate = ""
    Application.DisplayAlerts = False
    w.Delete
    SheetsActivated = Done()
End Function

Public Function AutoMacros() As String
    On Error Resume Next
    notes = ""
    ThisWorkbook.RunAutoMacros xlAutoOpen
    P Noted()
    ThisWorkbook.RunAutoMacros xlAutoClose
    P Noted()
    ThisWorkbook.RunAutoMacros xlAutoActivate
    P Noted()
    AutoMacros = Done()
End Function

Public Function WithArguments() As String
    On Error Resume Next
    notes = ""
    Application.Run "'LaterWith 7'"
    P Noted()
    Application.Run "LaterWith", 8
    P Noted()
    WithArguments = Done()
End Function

Public Function WindowsWatched() As String
    On Error Resume Next
    notes = ""
    ActiveWindow.OnWindow = "Activated"
    P Mid(ActiveWindow.OnWindow, InStrRev(ActiveWindow.OnWindow, "!"))
    ThisWorkbook.Windows(1).Activate
    P Noted()
    ActiveWindow.OnWindow = ""
    WindowsWatched = Done()
End Function
