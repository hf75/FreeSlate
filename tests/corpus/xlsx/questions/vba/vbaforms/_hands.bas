' Hands for the questions about dialogs: they press keys and the mouse on a dialog that is shown, by the messages Windows sends for them. The engine has
' a module of its own in place of this one, which passes the same to its window.
Option Explicit

Private Declare PtrSafe Function FindWindowA Lib "user32" (ByVal kind As String, ByVal title As String) As LongPtr
Private Declare PtrSafe Function GetWindow Lib "user32" (ByVal window As LongPtr, ByVal which As Long) As LongPtr
Private Declare PtrSafe Function GetFocus Lib "user32" () As LongPtr
Private Declare PtrSafe Function PostMessageA Lib "user32" (ByVal window As LongPtr, ByVal message As Long, ByVal word As LongPtr, ByVal value As LongPtr) As Long
Private Declare PtrSafe Function SetKeyboardState Lib "user32" (ByRef keys As Byte) As Long
Private Declare PtrSafe Function VkKeyScanW Lib "user32" (ByVal letter As Integer) As Integer
Private Declare PtrSafe Function MapVirtualKeyA Lib "user32" (ByVal key As Long, ByVal how As Long) As Long
Private Declare PtrSafe Function GetClassNameA Lib "user32" (ByVal window As LongPtr, ByVal text As String, ByVal length As Long) As Long
Private Declare PtrSafe Function GetDpiForWindow Lib "user32" (ByVal window As LongPtr) As Long

Private held(0 To 255) As Byte

' The window of a dialog's inside.
Private Function Inside(title As String) As LongPtr
    Inside = GetWindow(FindWindowA("ThunderDFrame", title), 5)
End Function

' Presses keys on the dialog in front, each word a key: letters stand for themselves, others for their names; "+" before a word is Shift, "^" Ctrl, "%" Alt.
Public Sub Keys(ByVal words As String)
    Dim word As Variant
    For Each word In Split(words, " ")
        If Len(word) > 0 Then Key CStr(word)
    Next
End Sub

' Types a text, each letter by its key.
Public Sub Types(ByVal text As String)
    Dim i As Long, code As Integer
    For i = 1 To Len(text)
        code = VkKeyScanW(AscW(Mid$(text, i, 1)))
        Hit code And 255, (code And 256) <> 0, (code And 512) <> 0, (code And 1024) <> 0
    Next
End Sub

Private Sub Key(ByVal word As String)
    Dim shift As Boolean, ctrl As Boolean, alt As Boolean, code As Long
    Do While Len(word) > 1
        Select Case Left$(word, 1)
            Case "+": shift = True
            Case "^": ctrl = True
            Case "%": alt = True
            Case Else: Exit Do
        End Select
        word = Mid$(word, 2)
    Loop
    Select Case word
        Case "Tab": code = 9
        Case "Enter": code = 13
        Case "Esc": code = 27
        Case "Space": code = 32
        Case "PgUp": code = 33
        Case "PgDn": code = 34
        Case "End": code = 35
        Case "Home": code = 36
        Case "Left": code = 37
        Case "Up": code = 38
        Case "Right": code = 39
        Case "Down": code = 40
        Case "Ins": code = 45
        Case "Del": code = 46
        Case "Back": code = 8
        Case "F1", "F2", "F3", "F4", "F5", "F6", "F7", "F8", "F9": code = 111 + CLng(Mid$(word, 2))
        Case Else: code = VkKeyScanW(AscW(word)): If (code And 256) <> 0 Then shift = True
            code = code And 255
    End Select
    Hit code, shift, ctrl, alt
End Sub

Private Sub Hit(ByVal code As Long, ByVal shift As Boolean, ByVal ctrl As Boolean, ByVal alt As Boolean)
    Dim window As LongPtr, value As Long, message As Long
    window = GetFocus()
    held(16) = IIf(shift, 128, 0): held(17) = IIf(ctrl, 128, 0): held(18) = IIf(alt, 128, 0): held(code) = 128
    SetKeyboardState held(0)
    value = 1 + 65536 * MapVirtualKeyA(code, 0)
    Select Case code
        Case 33 To 40, 45, 46: value = value Or &H1000000
    End Select
    message = IIf(alt And Not ctrl, &H104, &H100)
    If alt And Not ctrl Then value = value Or &H20000000
    PostMessageA window, message, code, value
    Settle
    window = GetFocus()
    held(code) = 0
    SetKeyboardState held(0)
    PostMessageA window, message + 1, code, value Or &HC0000000
    Settle
    held(16) = 0: held(17) = 0: held(18) = 0
    SetKeyboardState held(0)
End Sub

' Lets everything that was sent arrive.
Private Sub Settle()
    Dim i As Long
    For i = 1 To 4
        DoEvents
    Next
End Sub

' The mouse at a place of a dialog's inside, in points: pressed, moved, let go.
Public Sub Down(title As String, ByVal x As Double, ByVal y As Double, Optional ByVal button As Long = 1, Optional ByVal shift As Long)
    Mouse title, x, y, Choose(button, &H201, &H204, , &H207), Choose(button, 1, 2, , 16) + 4 * (shift And 3), shift
End Sub

Public Sub Move(title As String, ByVal x As Double, ByVal y As Double, Optional ByVal button As Long, Optional ByVal shift As Long)
    Mouse title, x, y, &H200, IIf(button = 0, 0, IIf(button = 2, 2, 1)) + 4 * (shift And 3), shift
End Sub

Public Sub Up(title As String, ByVal x As Double, ByVal y As Double, Optional ByVal button As Long = 1, Optional ByVal shift As Long)
    Mouse title, x, y, Choose(button, &H202, &H205, , &H208), 4 * (shift And 3), shift
End Sub

Public Sub Click(title As String, ByVal x As Double, ByVal y As Double, Optional ByVal button As Long = 1, Optional ByVal shift As Long)
    Move title, x, y, 0, shift
    Down title, x, y, button, shift
    Up title, x, y, button, shift
End Sub

Public Sub Twice(title As String, ByVal x As Double, ByVal y As Double)
    Click title, x, y
    Mouse title, x, y, &H203, 1, 0
    Up title, x, y
End Sub

Private Sub Mouse(title As String, ByVal x As Double, ByVal y As Double, ByVal message As Long, ByVal word As Long, ByVal shift As Long)
    Dim window As LongPtr, dots As Double
    window = Inside(title)
    dots = GetDpiForWindow(window) / 72
    held(16) = IIf(shift And 1, 128, 0): held(17) = IIf(shift And 2, 128, 0): held(18) = IIf(shift And 4, 128, 0)
    SetKeyboardState held(0)
    PostMessageA window, message, word, CLng(Int(x * dots)) + 65536 * CLng(Int(y * dots))
    Settle
    held(16) = 0: held(17) = 0: held(18) = 0
    SetKeyboardState held(0)
End Sub

' What the windows of the dialog in front are.
Public Function Windows(title As String) As String
    Dim frame As LongPtr, child As LongPtr, name As String
    frame = FindWindowA("ThunderDFrame", title)
    name = Space$(200)
    Windows = Left$(name, GetClassNameA(frame, name, 200)) & " " & GetDpiForWindow(frame)
    child = GetWindow(frame, 5)
    Do While child <> 0
        Windows = Windows & "; " & Left$(name, GetClassNameA(child, name, 200))
        If GetFocus() = child Then Windows = Windows & " has the keys"
        child = GetWindow(child, 5)
    Loop
End Function
