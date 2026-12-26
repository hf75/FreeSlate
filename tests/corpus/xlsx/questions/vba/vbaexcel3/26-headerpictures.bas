' Pictures of headers and footers: how large they get, what is cut off, their colors, on the pages that have headers of their own, after saving.
' Excel falls over the size of a picture that is not there, over a brightness beyond 1 and the like: none of that is asked.
' Beside it: questions/dialogs/_field.bmp, questions/dialogs/_sign.bmp
Option Explicit

Private Function Own(f As String) As String
    Own = ThisWorkbook.Path & "\" & f
End Function

Private Sub Tell(g As Object)
    Ps Mid(g.Filename, InStrRev(g.Filename, "\") + 1), g.Width, g.Height, g.LockAspectRatio, g.ColorType, g.Brightness, g.Contrast
    Ps g.CropLeft, g.CropTop, g.CropRight, g.CropBottom
End Sub

Public Function Sizes() As String
    Dim pic As Object
    With Workbooks.Add.Worksheets(1).PageSetup
        Set pic = .LeftHeaderPicture
        P0 pic
        pic.Filename = Own("_field.bmp"): Tell pic
        P .LeftHeader
        .LeftHeader = "&G"
        pic.Width = 45: Tell pic
        pic.LockAspectRatio = 0: pic.Height = 30: Tell pic
        pic.Width = 200: Tell pic
        pic.LockAspectRatio = -1: pic.Height = 60: Tell pic
        pic.Filename = Own("_sign.bmp"): Tell pic
        On Error Resume Next
        pic.Filename = Own("nothing.bmp"): Er
        pic.Filename = "": Er
        P .LeftHeader
    End With
    ActiveWorkbook.Close False
    Sizes = Done
End Function

Private Sub P0(g As Object)
    On Error Resume Next
    P g.Filename: Er
    Ps TypeName(g), TypeName(g.Parent)
End Sub

Public Function Crops() As String
    Dim pic As Object
    With Workbooks.Add.Worksheets(1).PageSetup
        Set pic = .RightFooterPicture
        pic.Filename = Own("_field.bmp"): Tell pic
        pic.CropLeft = 3: Tell pic
        pic.CropTop = 2: Tell pic
        pic.CropRight = -4: Tell pic
        pic.CropBottom = 1: Tell pic
        pic.CropLeft = 0: Tell pic
    End With
    ActiveWorkbook.Close False
    Crops = Done
End Function

Public Function Looks() As String
    Dim pic As Object, i
    With Workbooks.Add.Worksheets(1).PageSetup
        Set pic = .CenterHeaderPicture
        pic.Filename = Own("_sign.bmp")
        For Each i In Array(2, 3, 4, 1)
            pic.ColorType = i: Ps i, pic.ColorType, pic.Brightness, pic.Contrast
        Next
        For Each i In Array(0.7, 0.25, 0.5)
            pic.Brightness = i: Ps pic.ColorType, pic.Brightness, pic.Contrast
        Next
        For Each i In Array(0.8, 0.2, 0.5)
            pic.Contrast = i: Ps pic.ColorType, pic.Brightness, pic.Contrast
        Next
    End With
    ActiveWorkbook.Close False
    Looks = Done
End Function

Public Function Pages() As String
    Dim b As Workbook, pic As Object
    Set b = Workbooks.Add
    With b.Worksheets(1).PageSetup
        .DifferentFirstPageHeaderFooter = True: .OddAndEvenPagesHeaderFooter = True
        Set pic = .FirstPage.LeftHeader.Picture: pic.Filename = Own("_field.bmp"): pic.CropLeft = 3: Tell pic
        Set pic = .EvenPage.CenterFooter.Picture: pic.Filename = Own("_sign.bmp"): pic.ColorType = 3: Tell pic
        Set pic = .LeftFooterPicture: pic.Filename = Own("_sign.bmp"): pic.Width = 45: pic.ColorType = 4: .LeftFooter = "&G": Tell pic
        .LeftFooter = "": Tell .LeftFooterPicture
    End With
    b.SaveAs Own("heads.xlsx"), 51: b.Close False
    Set b = Workbooks.Open(Own("heads.xlsx"))
    With b.Worksheets(1).PageSetup
        Tell .FirstPage.LeftHeader.Picture
        Tell .EvenPage.CenterFooter.Picture
        Tell .LeftFooterPicture
    End With
    b.Close False
    Pages = Done
End Function
