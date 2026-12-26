' Parts of a workbook published as pages of the web: what may be published, in which order they are listed, what a page holds, what a file keeps of them, workbooks saved as pages.
Option Explicit

Private Function Own(f As String) As String
    Own = ThisWorkbook.Path & "\" & f
End Function

Private Function Book() As Workbook
    Dim s As Worksheet
    Set Book = Workbooks.Add
    Set s = Book.Worksheets(1): s.Name = "Data"
    s.Range("A1:C4").Value = 7: s.Range("B2").Formula = "=A1*2": s.Range("E9").Value = "far"
    s.PageSetup.PrintArea = "$A$1:$B$3"
End Function

' One of them: the number behind the name of the workbook is chance.
Private Function Told(o As PublishObject) As String
    Dim d As String
    d = o.DivID
    If d Like "*_#*" Then d = "book_n"
    Told = o.SourceType & " " & o.Sheet & " [" & o.Source & "] " & o.HtmlType & " " & d & " [" & o.Title & "] " & o.AutoRepublish & " " & Mid(o.Filename, InStrRev(o.Filename, "\") + 1)
End Function

Private Sub Tell(b As Workbook)
    Dim i As Long
    P b.PublishObjects.Count
    For i = 1 To b.PublishObjects.Count
        T Told(b.PublishObjects(i))
    Next
End Sub

Private Function Read(f As String) As String
    Dim n As Long
    n = FreeFile
    Open Own(f) For Input As #n
    Read = Input(LOF(n), #n)
    Close #n
End Function

' What a page holds of parts, tables and titles. Pages of Excel's end a table with a hidden row for the widths of its columns.
Private Function Page(f As String) As String
    Dim s As String
    s = Read(f)
    Page = "parts " & UBound(Split(s, "x:publishsource=")) & ", tables " & UBound(Split(s, "<table")) & ", titles " & UBound(Split(s, "<h1"))
End Function

Private Sub Try(b As Workbook, what As String, kind As Variant, file As String, Optional sheet As Variant, Optional source As Variant, Optional html As Variant, Optional div As Variant, Optional title As Variant)
    Dim o As PublishObject
    On Error Resume Next
    Set o = b.PublishObjects.Add(kind, file, sheet, source, html, div, title)
    If o Is Nothing Then T what & ": E" & Err.Number Else T what & ": " & Told(o)
    Err.Clear
End Sub

Public Function Adding() As String
    Dim b As Workbook, c As ChartObject
    Set b = Book
    Try b, "range", xlSourceRange, Own("a.htm"), "Data", "$A$1:$B$2"
    Try b, "address without dollars", xlSourceRange, Own("a.htm"), "Data", "a1:b2"
    Try b, "one cell", xlSourceRange, Own("a.htm"), "Data", "C3"
    Try b, "rows and columns", xlSourceRange, Own("a.htm"), "Data", "R1C1:R2C2"
    Try b, "no range", xlSourceRange, Own("a.htm"), "Data", "nonsense"
    Try b, "a range itself", xlSourceRange, Own("a.htm"), "Data", b.Worksheets(1).Range("A1:B2")
    Try b, "a sheet itself", xlSourceRange, Own("a.htm"), b.Worksheets(1), "A1"
    Try b, "number of a sheet", xlSourceRange, Own("a.htm"), 1, "A1"
    Try b, "no such sheet", xlSourceSheet, Own("a.htm"), "Nowhere"
    Try b, "sheet", xlSourceSheet, Own("a.htm"), "Data"
    Try b, "sheet in small letters", xlSourceSheet, Own("a.htm"), "data"
    Try b, "print area", xlSourcePrintArea, Own("a.htm"), "Data"
    Try b, "filter there is none", xlSourceAutoFilter, Own("a.htm"), "Data"
    Try b, "workbook", xlSourceWorkbook, Own("a.htm")
    Try b, "pivot table there is none", xlSourcePivotTable, Own("a.htm"), "Data", "none"
    Try b, "query there is none", xlSourceQuery, Own("a.htm"), "Data", "none"
    Try b, "calculating", xlSourceSheet, Own("a.htm"), "Data", "", xlHtmlCalc
    Try b, "listing", xlSourceSheet, Own("a.htm"), "Data", "", xlHtmlList
    Try b, "no file", xlSourceSheet, "", "Data"
    Try b, "bare file", xlSourceSheet, "bare.htm", "Data"
    Try b, "own id and title", xlSourceRange, Own("a.htm"), "Data", "A1", xlHtmlStatic, "mine", "T & <b>"
    Set c = b.Worksheets(1).ChartObjects.Add(100, 10, 200, 100): c.Chart.SetSourceData b.Worksheets(1).Range("A1:C4")
    Try b, "chart in a sheet", xlSourceChart, Own("a.htm"), "Data", c.Name
    b.Charts.Add.Name = "Big"
    Try b, "chart sheet", xlSourceChart, Own("a.htm"), "Big", ""
    Try b, "chart sheet as a sheet", xlSourceSheet, Own("a.htm"), "Big", ""
    b.Close False
    Adding = Done
End Function

Public Function Order_And_Members() As String
    Dim b As Workbook, s As Worksheet, o As PublishObject, v As Variant
    Set b = Book
    Tell b
    Set s = b.Worksheets.Add(After:=b.Worksheets(1)): s.Name = "More"
    For Each v In Array("B1", "A1:B2", "A1", "a1:b2")
        b.PublishObjects.Add xlSourceRange, Own("a.htm"), "Data", v, , "d" & Replace(v, ":", "")
    Next
    b.PublishObjects.Add xlSourceSheet, Own("b.htm"), "More", , , "more"
    b.PublishObjects.Add xlSourcePrintArea, Own("c.htm"), "Data", , , "print"
    b.PublishObjects.Add xlSourceSheet, Own("b.htm"), "Data", , , "data"
    Tell b
    On Error Resume Next
    Set o = b.PublishObjects(1)
    P TypeName(b.PublishObjects) & " " & TypeName(o) & " " & TypeName(o.Parent) & " " & TypeName(b.PublishObjects.Parent): Er
    P b.PublishObjects("a.htm").Title: Er
    P b.PublishObjects(99).Title: Er
    P b.PublishObjects(0).Title: Er
    P b.PublishObjects.Item(2).Source: Er
    o.Title = "new": Note
    o.AutoRepublish = True: Note
    o.HtmlType = 1: Note
    o.HtmlType = 0: Note
    o.Filename = Own("z.htm"): Note
    T Told(o)
    o.Delete: Note
    P b.PublishObjects.Count
    P o.Title: Note
    b.PublishObjects.Delete: Note
    P b.PublishObjects.Count
    b.Close False
    Order_And_Members = Done
End Function

Public Function Pages() As String
    Dim b As Workbook, o As PublishObject, other As PublishObject
    Set b = Book
    Set o = b.PublishObjects.Add(xlSourceRange, Own("p.htm"), "Data", "A1:B2", , "one")
    o.Publish: T Page("p.htm")
    o.Publish: T Page("p.htm")
    o.Publish True: T Page("p.htm")
    Set other = b.PublishObjects.Add(xlSourceRange, Own("p.htm"), "Data", "A1:B2", , "two", "Second")
    other.Publish: T Page("p.htm")
    o.Publish False: T Page("p.htm")
    P InStr(Read("p.htm"), "Second") > InStr(Read("p.htm"), "x:publishsource="): P InStr(Read("p.htm"), ">14<") > 0
    b.Worksheets(1).Range("A1").Value = 50: o.Publish
    P InStr(Read("p.htm"), ">100<") > 0: P InStr(Read("p.htm"), ">14<") > 0
    other.Publish: P InStr(Read("p.htm"), ">14<") > 0
    b.PublishObjects.Publish: T Page("p.htm")
    other.Publish True: T Page("p.htm")
    b.Close False
    Pages = Done
End Function

Public Function Kept() As String
    Dim b As Workbook
    Set b = Book
    b.PublishObjects.Add xlSourceRange, Own("a.htm"), "Data", "A1:B2", , "mine", "A ""title"" & more"
    b.PublishObjects.Add xlSourceSheet, Own("b.htm"), "Data", , , "all"
    b.PublishObjects.Add xlSourcePrintArea, Own("c.htm"), "Data", , , "print"
    b.PublishObjects.Add(xlSourceRange, Own("d.htm"), "Data", "C3", , "again").AutoRepublish = True
    b.SaveAs Own("kept.xlsx"), 51: Tell b
    ' Excel asks whether it is to publish parts each time a workbook is saved, and does not where alerts are off.
    P Dir(Own("d.htm"))
    b.Close False
    Set b = Workbooks.Open(Own("kept.xlsx")): Tell b
    b.Close False
    Kept = Done
End Function

Public Function Whole_Workbooks() As String
    Dim b As Workbook
    Set b = Book
    b.SaveAs Own("whole.htm"), xlHtml
    P b.FileFormat: P b.Name: P b.Saved
    b.SaveAs Own("whole.mht"), xlWebArchive
    P b.FileFormat: P b.Name
    P InStr(Read("whole.mht"), "MIME-Version: 1.0") > 0: P InStr(Read("whole.htm"), "<html") > 0
    b.SaveAs Own("whole.xlsx"), 51: P b.FileFormat
    b.Close False
    Whole_Workbooks = Done
End Function
