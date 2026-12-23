' Pages: PageSetup with all it has, print areas and titles, headers and footers, page breaks.
'== Questions
Option Explicit

Public Function Defaults() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = 1
    With ws.PageSetup
        P TypeName(ws.PageSetup): Er
        P .Orientation: Er: P .PaperSize: Er: P .Zoom: Er: P .FitToPagesWide: Er: P .FitToPagesTall: Er: P .FirstPageNumber: Er: P .Order: Er
        P .LeftMargin: Er: P .RightMargin: Er: P .TopMargin: Er: P .BottomMargin: Er: P .HeaderMargin: Er: P .FooterMargin: Er
        P .CenterHorizontally: Er: P .CenterVertically: Er: P .PrintGridlines: Er: P .PrintHeadings: Er: P .PrintNotes: Er: P .PrintComments: Er: P .PrintErrors: Er: P .BlackAndWhite: Er: P .Draft: Er
        P .PrintArea: Er: P .PrintTitleRows: Er: P .PrintTitleColumns: Er
        P .LeftHeader: Er: P .CenterHeader: Er: P .RightHeader: Er: P .LeftFooter: Er: P .CenterFooter: Er: P .RightFooter: Er
        P .OddAndEvenPagesHeaderFooter: Er: P .DifferentFirstPageHeaderFooter: Er: P .ScaleWithDocHeaderFooter: Er: P .AlignMarginsHeaderFooter: Er
        P .EvenPage.CenterHeader.Text: Er: P .FirstPage.LeftFooter.Text: Er: P TypeName(.LeftHeaderPicture): Er: P .LeftHeaderPicture.Filename: Er
        P .ChartSize: Er
    End With
    Defaults = Done()
End Function

Public Function Turning() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C3").Value = 1
    With ws.PageSetup
        .Orientation = xlLandscape: Note: P .Orientation: Er
        .Orientation = 5: Note: P .Orientation: Er
    End With
    Turning = Done()
End Function

Public Function Scaling() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C3").Value = 1
    With ws.PageSetup
        .Zoom = 80: Note: P .Zoom: Er: .Zoom = 9: Note: .Zoom = 401: Note: P .Zoom: Er
        .Zoom = False: Note: P .Zoom: Er: P .FitToPagesWide: Er: P .FitToPagesTall: Er
        .FitToPagesWide = 1: Note: .FitToPagesTall = False: Note: P .FitToPagesWide: Er: P .FitToPagesTall: Er
        .Zoom = 100: Note: P .FitToPagesWide: Er: P .Zoom: Er
        .FitToPagesTall = 3: Note: P .Zoom: Er: P .FitToPagesTall: Er
    End With
    Scaling = Done()
End Function

Public Function Numbering() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C3").Value = 1
    With ws.PageSetup
        .FirstPageNumber = 5: Note: P .FirstPageNumber: Er: .FirstPageNumber = xlAutomatic: Note: P .FirstPageNumber: Er
        .Order = xlOverThenDown: Note: P .Order: Er: .Order = 7: Note: P .Order: Er
    End With
    Numbering = Done()
End Function

Public Function Margins() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C3").Value = 1
    With ws.PageSetup
        .LeftMargin = Application.InchesToPoints(0.5): Note: P .LeftMargin: Er: .TopMargin = Application.CentimetersToPoints(2): Note: P .TopMargin: Er: .LeftMargin = -1: Note: P .LeftMargin: Er: .HeaderMargin = 20: Note: P .HeaderMargin: Er
        .RightMargin = 0: Note: P .RightMargin: Er: .BottomMargin = 36.5: Note: P .BottomMargin: Er: .FooterMargin = 5000: Note: P .FooterMargin: Er
    End With
    Margins = Done()
End Function

Public Function Marks() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C3").Value = 1
    With ws.PageSetup
        .CenterHorizontally = True: Note: P .CenterHorizontally: Er: .CenterVertically = True: P .CenterVertically: Er: .PrintGridlines = True: P .PrintGridlines: Er: .PrintHeadings = True: P .PrintHeadings: Er
        .BlackAndWhite = True: P .BlackAndWhite: Er: .Draft = True: P .Draft: Er
        .CenterHorizontally = "yes": Note: .PrintGridlines = 5: Note: P .PrintGridlines: Er
    End With
    Marks = Done()
End Function

Public Function NotesAndErrors() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C3").Value = 1
    With ws.PageSetup
        .PrintComments = xlPrintSheetEnd: Note: P .PrintComments: Er: P .PrintNotes: Er: .PrintComments = xlPrintInPlace: Note: P .PrintComments: Er: P .PrintNotes: Er
        .PrintNotes = False: Note: P .PrintComments: Er: .PrintNotes = True: Note: P .PrintComments: Er
        .PrintErrors = xlPrintErrorsNA: Note: P .PrintErrors: Er: .PrintErrors = xlPrintErrorsBlank: Note: P .PrintErrors: Er: .PrintErrors = 9: Note: P .PrintErrors: Er
    End With
    NotesAndErrors = Done()
End Function

Public Function Heads() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C3").Value = 1
    With ws.PageSetup
        .CenterHeader = "&""Arial,Bold""&12Title &P of &N": Note: P .CenterHeader: Er
        .LeftHeader = "left": .RightHeader = "&D": .LeftFooter = "&F": .CenterFooter = "a && b": .RightFooter = "&A": Note: P .LeftHeader: Er: P .RightHeader: Er: P .LeftFooter: Er: P .CenterFooter: Er: P .RightFooter: Er
        .CenterFooter = String(260, "x"): Note: P Len(.CenterFooter): Er
        .LeftHeader = "&Lleft&Cmid": Note: P .LeftHeader: Er: P .CenterHeader: Er
        .LeftHeader = "": Note: P .LeftHeader: Er: P .CenterHeader: Er
        .RightHeader = "two" & vbLf & "lines": Note: P .RightHeader: Er
        .RightHeader = 5: Note: P .RightHeader: Er
    End With
    Heads = Done()
End Function

Public Function ScalesAndAligns() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C3").Value = 1
    With ws.PageSetup
        .ScaleWithDocHeaderFooter = False: Note: P .ScaleWithDocHeaderFooter: Er: .AlignMarginsHeaderFooter = False: Note: P .AlignMarginsHeaderFooter: Er
        .OddAndEvenPagesHeaderFooter = True: Note: P .OddAndEvenPagesHeaderFooter: Er
        .DifferentFirstPageHeaderFooter = True: Note: P .DifferentFirstPageHeaderFooter: Er
    End With
    ScalesAndAligns = Done()
End Function

Public Function EvenHeads() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C3").Value = 1
    With ws.PageSetup
        .CenterHeader = "odd"
        .OddAndEvenPagesHeaderFooter = True: Note: .EvenPage.CenterHeader.Text = "even": Note: P .EvenPage.CenterHeader.Text: Er: P .CenterHeader: Er
    End With
    EvenHeads = Done()
End Function

Public Function FirstHeads() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C3").Value = 1
    With ws.PageSetup
        .DifferentFirstPageHeaderFooter = True: Note: .FirstPage.CenterHeader.Text = "first": Note: P .FirstPage.CenterHeader.Text: Er: P .FirstPage.LeftHeader.Text: Er
    End With
    FirstHeads = Done()
End Function

Public Function Papers() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C3").Value = 1
    With ws.PageSetup
        .PaperSize = xlPaperA3: Note: P .PaperSize: Er
    End With
    Papers = Done()
End Function

Public Function Areas() As String
    Dim ws As Worksheet, i As Long
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:F60").Value = 1
    With ws.PageSetup
        .PrintArea = "A1:C10": Note: P .PrintArea: Er: P ws.Range("Print_Area").Address: Er: P ws.Names.Count: Er: P ws.Names(1).Name: Er
        .PrintArea = "$A$1:$B$5,$D$1:$E$5": Note: P .PrintArea: Er
        .PrintArea = ws.Range("B2:C3").Address: Note: P .PrintArea: Er
        .PrintArea = "nothing": Note: P .PrintArea: Er
        .PrintArea = "A:C": Note: P .PrintArea: Er
        .PrintArea = "R1C1:R2C2": Note: P .PrintArea: Er
        .PrintArea = "Data!A1:B2": Note: P .PrintArea: Er
        .PrintArea = "": Note: P .PrintArea: Er: P ws.Names.Count: Er
        ActiveWorkbook.Names.Add "Here", "=Data!$B$2:$D$4": .PrintArea = "Here": Note: P .PrintArea: Er
        .PrintArea = False: Note: P .PrintArea: Er
        .PrintTitleRows = "$1:$2": Note: P .PrintTitleRows: Er: .PrintTitleRows = "3:3": Note: P .PrintTitleRows: Er: .PrintTitleRows = "A1:B2": Note: P .PrintTitleRows: Er: .PrintTitleRows = "$1:$2,$4:$4": Note
        .PrintTitleColumns = "$A:$B": Note: P .PrintTitleColumns: Er: .PrintTitleColumns = "C1": Note: P .PrintTitleColumns: Er: P ws.Names.Count: Er
        .PrintTitleRows = "": Note: P .PrintTitleRows: Er: .PrintTitleColumns = "": P ws.Names.Count: Er
    End With
    ActiveWorkbook.Names("Here").Delete
    Areas = Done()
End Function

Public Function Breaks() As String
    Dim ws As Worksheet, b As Object
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C20").Value = 1
    P ws.HPageBreaks.Count: Er: P ws.VPageBreaks.Count: Er
    Set b = ws.HPageBreaks.Add(ws.Range("A5")): Note: P TypeName(b): Er: P b.Location.Address: Er: P b.Type: Er: P b.Extent: Er
    P ws.HPageBreaks.Count: Er: P ws.VPageBreaks.Count: Er: P ws.HPageBreaks(1).Location.Address: Er
    ws.HPageBreaks.Add Before:=ws.Range("C10"): Note: P ws.HPageBreaks.Count: Er: P ws.VPageBreaks.Count: Er: P ws.HPageBreaks(2).Location.Address: Er
    ws.VPageBreaks.Add ws.Range("B1"): Note: P ws.VPageBreaks.Count: Er: P ws.VPageBreaks(1).Location.Address: Er: P ws.VPageBreaks(1).Type: Er
    ws.HPageBreaks.Add ws.Range("A1"): Note: ws.VPageBreaks.Add ws.Range("A3"): Note
    P ws.Rows(5).PageBreak: Er: P ws.Rows(6).PageBreak: Er: P ws.Columns(2).PageBreak: Er: P ws.Range("A5").PageBreak: Er: P ws.Range("B5").PageBreak: Er: P ws.Range("B7").PageBreak: Er: P ws.Range("C5").PageBreak: Er
    ws.Rows(7).PageBreak = xlPageBreakManual: Note: P ws.HPageBreaks.Count: Er: P ws.HPageBreaks(2).Location.Address: Er
    ws.Rows(7).PageBreak = xlPageBreakNone: Note: P ws.HPageBreaks.Count: Er
    ws.Columns("C").PageBreak = xlManual: Note: P ws.VPageBreaks.Count: Er
    ws.Range("C15").PageBreak = xlPageBreakManual: Note: P ws.HPageBreaks.Count: Er: P ws.VPageBreaks.Count: Er
    ws.Rows(3).Insert: P ws.HPageBreaks(1).Location.Address: Er
    b.Delete: Note: P ws.HPageBreaks.Count: Er: P b.Type: Er
    Set ws.HPageBreaks(1).Location = ws.Range("A8"): Note: P ws.HPageBreaks(1).Location.Address: Er
    ws.ResetAllPageBreaks: Note: P ws.HPageBreaks.Count: Er: P ws.VPageBreaks.Count: Er
    P ws.HPageBreaks(1): Er
    ws.HPageBreaks.Add ws.Range("4:4"): Note: P ws.HPageBreaks.Count: Er
    ws.Cells.PageBreak = xlPageBreakNone: Note: P ws.HPageBreaks.Count: Er
    Breaks = Done()
End Function

' As Excel recorded it for years, all of it.
Public Function AsRecorded() As String
    On Error Resume Next
    Fresh
    ActiveSheet.Range("A1:B3").Value = 5
    Application.PrintCommunication = False
    With ActiveSheet.PageSetup
        .PrintTitleRows = "$1:$1"
        .PrintTitleColumns = ""
    End With
    Application.PrintCommunication = True
    ActiveSheet.PageSetup.PrintArea = "$A$1:$B$3"
    With ActiveSheet.PageSetup
        .LeftHeader = ""
        .CenterHeader = "&A"
        .RightHeader = ""
        .LeftFooter = ""
        .CenterFooter = "Page &P"
        .RightFooter = ""
        .LeftMargin = Application.InchesToPoints(0.708661417322835)
        .RightMargin = Application.InchesToPoints(0.708661417322835)
        .TopMargin = Application.InchesToPoints(0.78740157480315)
        .BottomMargin = Application.InchesToPoints(0.78740157480315)
        .HeaderMargin = Application.InchesToPoints(0.31496062992126)
        .FooterMargin = Application.InchesToPoints(0.31496062992126)
        .PrintHeadings = False
        .PrintGridlines = False
        .PrintComments = xlPrintNoComments
        .CenterHorizontally = False
        .CenterVertically = False
        .Orientation = xlPortrait
        .Draft = False
        .PaperSize = xlPaperA4
        .FirstPageNumber = xlAutomatic
        .Order = xlDownThenOver
        .BlackAndWhite = False
        .Zoom = 100
        .PrintErrors = xlPrintErrorsDisplayed
        .OddAndEvenPagesHeaderFooter = False
        .DifferentFirstPageHeaderFooter = False
        .ScaleWithDocHeaderFooter = True
        .AlignMarginsHeaderFooter = True
        .EvenPage.LeftHeader.Text = ""
        .EvenPage.CenterHeader.Text = ""
        .FirstPage.LeftHeader.Text = ""
        .FirstPage.RightFooter.Text = ""
    End With
    Note
    With ActiveSheet.PageSetup
        P .PrintTitleRows: Er: P .PrintArea: Er: P .CenterHeader: Er: P .CenterFooter: Er: P .LeftMargin: Er: P .TopMargin: Er: P .HeaderMargin: Er: P .Orientation: Er: P .Zoom: Er
    End With
    AsRecorded = Done()
End Function
