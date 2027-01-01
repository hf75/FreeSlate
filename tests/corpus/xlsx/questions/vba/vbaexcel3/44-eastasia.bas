' East Asia in a German Excel: how wide numbers are that show signs the cell's font lacks, and what becomes of dates and times
' typed as they are written there.
Option Explicit

' A text out of signs by their numbers and of texts.
Private Function U(ParamArray a()) As String
    Dim i, s As String
    For i = 0 To UBound(a)
        If VarType(a(i)) = vbString Then s = s & a(i) Else s = s & ChrW(a(i))
    Next
    U = s
End Function

' The width of a column in points that holds a number with three of a sign, and the one below which the number is hidden.
Private Sub Wide(f As String, ParamArray signs())
    Dim c As Range, s, i As Long
    Set c = ActiveSheet.Range("B2")
    For Each s In signs
        ActiveSheet.Cells.Clear
        c.Font.Name = f
        c.NumberFormat = "0""" & ChrW(s) & ChrW(s) & ChrW(s) & """"
        c.Value = 1
        c.EntireColumn.AutoFit
        P c.EntireColumn.Width
        For i = 200 To 10 Step -1
            c.ColumnWidth = i / 10
            If Left(c.Text, 1) = "#" Then P c.EntireColumn.Width: Exit For
        Next
    Next
End Sub

Public Function Wide_() As String
    ActiveWorkbook.Worksheets(1).Activate
    Wide "Calibri", &H5E74, &HB144, &H3042, &H20AC, &HFF11
    Wide "Arial", &H5E74, &HB144, &H3042, &H20AC, &HFF11
    Wide "MS Gothic", &H5E74, &HB144, &H20AC
    Wide "Times New Roman", &H5E74, &HB144
    Wide_ = Done
End Function

' Types texts into cells of a format and notes what the cells hold.
Private Sub Typed(fmt As String, ParamArray texts())
    Dim s, c As Range
    Set c = ActiveSheet.Range("A1")
    For Each s In texts
        ActiveSheet.Cells.Clear
        If fmt <> "" Then c.NumberFormat = fmt
        c.FormulaLocal = s
        P c.Value2
        If c.NumberFormat <> fmt Then P c.NumberFormat
    Next
End Sub

Public Function Typed_() As String
    Dim y, m, d, f
    y = &H5E74: m = &H6708: d = &H65E5
    ActiveWorkbook.Worksheets(1).Activate
    For Each f In Array("General", "[$-411]ge.m.d;@", "[$-804]yyyy""" & ChrW(y) & """m""" & ChrW(m) & """d""" & ChrW(d) & """")
        Typed CStr(f), U("2026", y, "1", m, "2", d), U("1", m, "2", d), U("2026", y, "1", m), U(&H4EE4, &H548C, "8", y, "1", m, "2", d), "R8.1.2", "H30/5/1", U(&H6C11, &H570B, "115", y, "1", m, "2", d)
        Typed CStr(f), U("2026", &HB144, " 1", &HC6D4, " 2", &HC77C), U("10", &H6642, "30", &H5206), U("10", &H65F6, "30", &H5206, "15", &H79D2), U(&H5348, &H5F8C, "10:30"), U(&H4E0B, &H5348, "10:30"), U("10:30 ", &H5348, &H5F8C)
        Typed CStr(f), U(&HFF11, &HFF12, &HFF13), U(&HFF11, "/", &HFF12, "/2026"), U(&H4E00, &H4E8C, &H4E09)
    Next
    Typed_ = Done
End Function

' Days of other calendars typed as these show them are still days of the common one.
Public Function Calendars_() As String
    Dim t, l
    ActiveWorkbook.Worksheets(1).Activate
    For Each t In Array("2", "3", "5", "6", "7", "8", "B", "E", "10")
        For Each l In Array("0411", "0804", "0412", "0000")
            Typed "[$-" & t & l & "]dd/mm/yyyy", "1.2.2026", "1.2.1447", "1.2"
            Typed "[$-" & Right("0" & Hex(CLng("&H" & t) + 128), 2) & l & "]dd/mm/yyyy", "1.2.2026", "1.2.1447"
        Next
    Next
    Calendars_ = Done
End Function
