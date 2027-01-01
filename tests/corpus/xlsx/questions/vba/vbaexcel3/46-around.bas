' The color BorderAround gives: by a number for it, by itself and by the theme, in calls by places and by names.
Option Explicit

Private Sub Lined(r As Range)
    Ps r.Borders(8).Color, r.Borders(8).LineStyle, r.Borders(8).Weight
    r.Borders.LineStyle = xlNone
End Sub

Public Function Around_() As String
    Dim r As Range
    Set r = ActiveSheet.Range("C3:D4")
    r.BorderAround xlDash, , , vbBlue: Lined r
    r.BorderAround xlDash, , xlColorIndexAutomatic, vbBlue: Lined r
    r.BorderAround xlDash, , 3, vbBlue: Lined r
    r.BorderAround 1, 2, Color:=255: Lined r
    r.BorderAround 1, Color:=vbBlue: Lined r
    r.BorderAround Color:=vbBlue: Lined r
    r.BorderAround 1, 2, 0, 255: Lined r
    r.BorderAround 1, 2, , 255, 5: Lined r
    r.BorderAround 1, 2, 3, , 5: Lined r
    r.BorderAround ColorIndex:=3, Color:=vbBlue: Lined r
    r.BorderAround LineStyle:=xlDouble, ColorIndex:=5, ThemeColor:=5: Lined r
    r.BorderAround Weight:=xlThick, Color:=vbGreen: Lined r
    Around_ = Done
End Function
