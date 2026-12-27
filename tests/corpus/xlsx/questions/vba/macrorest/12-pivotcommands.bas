' The commands of Excel 4 on pivot tables: fields, items, groups, the wizard, and what there is to know of them.
Private Function V(ByVal o As Object, ByVal n As String) As String
    Dim r
    On Error Resume Next
    r = CallByName(o, n, VbGet)
    If Err.Number <> 0 Then V = "!" Else V = CStr(r)
    Err.Clear
End Function

' A table of twelve rows with a pivot table over it.
Private Function Table_() As Worksheet
    Dim w As Workbook, s As Worksheet, d, i, c As PivotCache, t As PivotTable
    Set w = Workbooks.Add
    Set s = w.Worksheets(1)
    s.Name = "Data"
    s.Range("A1:F1").Value = Array("Region", "Product", "Year", "Sales", "Units", "Day")
    For i = 0 To 11
        s.Cells(i + 2, 1).Value = Array("North", "South", "West")(i Mod 3)
        s.Cells(i + 2, 2).Value = Array("Apples", "Pears")(i Mod 2)
        s.Cells(i + 2, 3).Value = 2024 + i \ 6
        s.Cells(i + 2, 4).Value = 20 + 10 * i
        s.Cells(i + 2, 5).Value = 2 + i
        s.Cells(i + 2, 6).Value = DateSerial(2024, 1 + i * 2, 5)
    Next
    Set Table_ = w.Worksheets.Add
    Table_.Name = "P"
    Set c = w.PivotCaches.Create(1, s.Range("A1:F13"))
    Set t = c.CreatePivotTable(Table_.Range("A5"), "P1")
    t.PivotFields("Region").Orientation = 1
    t.PivotFields("Product").Orientation = 2
    t.AddDataField t.PivotFields("Sales"), "Sum of Sales", -4157
    Table_.Activate
    Table_.Range("A5").Select
End Function

Private Function Look(ByVal s As Worksheet) As String
    Dim t, p As PivotTable, f, i, n
    On Error Resume Next
    For Each p In s.PivotTables
        t = t & "[" & p.Name & " " & p.TableRange2.Address(False, False) & " " & p.RowGrand & p.ColumnGrand & " " & p.DataBodyRange.Cells(p.DataBodyRange.Cells.Count).Text
        For Each f In p.PivotFields
            n = 0: n = f.Orientation
            If n >= 1 And n <= 3 Then
                t = t & " " & f.SourceName & IIf(f.Name <> f.SourceName, "=" & f.Name, "") & ":" & n & "." & f.Position & "("
                For Each i In f.PivotItems
                    t = t & i.Name & IIf(i.Visible, "", "-") & " "
                Next
                t = t & ")"
                If f.Subtotals(1) Then t = t & "auto"
                For i = 2 To 12
                    If f.Subtotals(i) Then t = t & "s" & i
                Next
            End If
        Next
        For Each f In p.DataFields
            t = t & " |" & f.Name & " of " & f.SourceName & " " & f.Function & " " & f.NumberFormat
        Next
        t = t & "]"
    Next
    Look = t
    Err.Clear
End Function

Private Sub Try_(ByVal commands As String, Optional ByVal cell As String = "A5")
    Dim s As Worksheet, k, r
    Set s = Table_
    s.Range(cell).Select
    For Each k In Split(commands, ";;")
        r = ExecuteExcel4Macro(CStr(k))
        P r
    Next
    P Look(s)
    s.Parent.Saved = True
    s.Parent.Close False
End Sub

Private Sub Ask_(ByVal commands As String, Optional ByVal cell As String = "A5")
    Dim s As Worksheet, k, r
    Set s = Table_
    s.Range(cell).Select
    For Each k In Split(commands, ";;")
        r = ExecuteExcel4Macro(CStr(k))
        P r
    Next
    s.Parent.Saved = True
    s.Parent.Close False
End Sub

Function Adding() As String
    Try_ "PIVOT.ADD.DATA(""P1"",""Units"")"
    Try_ "PIVOT.ADD.FIELDS(""P1"",""Product"",""Region"",""Year"",FALSE)"
    Try_ "PIVOT.ADD.FIELDS(""P1"",{""Product"",""Region""})"
    Try_ "PIVOT.ADD.FIELDS(""P1"",""Year"",,,TRUE)"
    Try_ "PIVOT.ADD.FIELDS(""P1"",,""Year"",,TRUE)"
    Try_ "PIVOT.ADD.FIELDS(""P1"",""Year"")"
    Try_ "PIVOT.ADD.FIELDS(,""Year"")"
    Adding = Done
End Function

Function Fields() As String
    Try_ "PIVOT.FIELD(""P1"",""Region"",2)"
    Try_ "PIVOT.FIELD(""P1"",""Region"",0)"
    Try_ "PIVOT.FIELD(""P1"",""Region"",3)"
    Try_ "PIVOT.FIELD(""P1"",""Units"",4)"
    Try_ "PIVOT.FIELD(""P1"",""Year"",1,1)"
    Try_ "PIVOT.FIELD(""P1"",{""Year"",""Units""},1)"
    Fields = Done
End Function

Function FieldsOut() As String
    Try_ "PIVOT.FIELD(""P1"",""Sum of Sales"",0)"
    FieldsOut = Done
End Function

Function Properties() As String
    Try_ "PIVOT.FIELD.PROPERTIES(""P1"",""Region"",""Area"")"
    Try_ "PIVOT.FIELD.PROPERTIES(""P1"",""Region"",,1,0)"
    Try_ "PIVOT.FIELD.PROPERTIES(""P1"",""Region"",,,18)"
    Try_ "PIVOT.FIELD.PROPERTIES(""P1"",""Region"",,,1)"
    Try_ "PIVOT.FIELD.PROPERTIES(""P1"",""Region"",,2)"
    Try_ "PIVOT.FIELD.PROPERTIES(""P1"",""Sum of Sales"",""S2"",,16,""0.00"")"
    Try_ "PIVOT.FIELD.PROPERTIES(""P1"",""Sum of Sales"",,,16)"
    Properties = Done
End Function

Function Items() As String
    Try_ "PIVOT.ITEM(""P1"",""Region"",""South"",1)"
    Try_ "PIVOT.ITEM(""P1"",""Region"",""South"",9)"
    Try_ "PIVOT.ITEM(""P1"",""Region"",""Nope"",1)"
    Try_ "PIVOT.ITEM.PROPERTIES(""P1"",""Region"",""South"",""Sud"",1,TRUE)"
    Try_ "PIVOT.ITEM.PROPERTIES(""P1"",""Region"",""South"",,,FALSE)"
    Try_ "PIVOT.FIELD(""P1"",""Year"",3);;PIVOT.ITEM.PROPERTIES(""P1"",""Year"",""2025"",,,,TRUE)"
    Items = Done
End Function

Function Pages() As String
    Try_ "PIVOT.REFRESH(""P1"")"
    Try_ "PIVOT.REFRESH()"
    Try_ "PIVOT.REFRESH(""Px"")"
    Try_ "PIVOT.FIELD(""P1"",""Year"",3);;PIVOT.SHOW.PAGES(""P1"",""Year"")"
    Pages = Done
End Function

Function TheWizard() As String
    Try_ "PIVOT.TABLE.WIZARD(1,'Data'!R1C1:R13C6,'P'!R20C1,""P2"")"
    Try_ "PIVOT.TABLE.WIZARD(1,'Data'!R1C1:R13C6,'P'!R20C1,""P2"",FALSE,FALSE)"
    Try_ "PIVOT.TABLE.WIZARD(1,'Data'!R1C1:R13C6)"
    Try_ "PIVOT.TABLE.WIZARD()"
    Try_ "PIVOT.TABLE.WIZARD(4,""P1"",'P'!R20C1,""P3"")"
    TheWizard = Done
End Function

Function Groups() As String
    Try_ "PIVOT.FIELD(""P1"",""Units"",1,1);;SELECT('P'!R7C1);;PIVOT.FIELD.GROUP(1,20,5)"
    Try_ "SELECT('P'!R7C1:R8C1);;PIVOT.FIELD.GROUP()"
    Try_ "PIVOT.FIELD(""P1"",""Units"",1,1);;SELECT('P'!R7C1);;PIVOT.FIELD.GROUP(1,20,5);;PIVOT.FIELD.UNGROUP()"
    Groups = Done
End Function

Function GroupedDays() As String
    Try_ "PIVOT.ADD.FIELDS(""P1"",""Day"",""Product"");;SELECT('P'!R7C1);;PIVOT.FIELD.GROUP(TRUE,TRUE,1,16)"
    Try_ "PIVOT.ADD.FIELDS(""P1"",""Day"",""Product"");;SELECT('P'!R7C1);;PIVOT.FIELD.GROUP(,,,48)"
    GroupedDays = Done
End Function

Function TableFacts() As String
    Ask_ "GET.PIVOT.TABLE(3,""P1"");;GET.PIVOT.TABLE(4,""P1"");;GET.PIVOT.TABLE(5,""P1"");;GET.PIVOT.TABLE(6,""P1"");;GET.PIVOT.TABLE(7,""P1"");;GET.PIVOT.TABLE(8,""P1"");;GET.PIVOT.TABLE(9,""P1"");;GET.PIVOT.TABLE(10,""P1"");;GET.PIVOT.TABLE(11,""P1"");;GET.PIVOT.TABLE(12,""P1"");;GET.PIVOT.TABLE(13,""P1"");;GET.PIVOT.TABLE(14,""P1"");;GET.PIVOT.TABLE(15,""P1"");;GET.PIVOT.TABLE(16,""P1"");;GET.PIVOT.TABLE(17,""P1"");;GET.PIVOT.TABLE(18,""P1"");;GET.PIVOT.TABLE(19,""P1"");;GET.PIVOT.TABLE(20,""P1"");;GET.PIVOT.TABLE(21,""P1"");;GET.PIVOT.TABLE(22,""P1"");;GET.PIVOT.TABLE(23,""P1"")"
    Ask_ "GET.PIVOT.TABLE(11);;GET.PIVOT.TABLE(11,""Px"")"
    Ask_ "PIVOT.FIELD(""P1"",""Year"",3);;GET.PIVOT.TABLE(9,""P1"");;GET.PIVOT.TABLE(11,""P1"");;GET.PIVOT.TABLE(12,""P1"");;GET.PIVOT.TABLE(15,""P1"");;GET.PIVOT.TABLE(16,""P1"")"
    TableFacts = Done
End Function

Function FieldFacts() As String
    Ask_ "GET.PIVOT.FIELD(1,""Region"",""P1"");;GET.PIVOT.FIELD(2,""Region"",""P1"");;GET.PIVOT.FIELD(3,""Region"",""P1"");;GET.PIVOT.FIELD(4,""Region"",""P1"");;GET.PIVOT.FIELD(5,""Region"",""P1"");;GET.PIVOT.FIELD(6,""Region"",""P1"");;GET.PIVOT.FIELD(7,""Region"",""P1"");;GET.PIVOT.FIELD(8,""Region"",""P1"");;GET.PIVOT.FIELD(9,""Region"",""P1"");;GET.PIVOT.FIELD(10,""Region"",""P1"");;GET.PIVOT.FIELD(11,""Region"",""P1"");;GET.PIVOT.FIELD(12,""Region"",""P1"");;GET.PIVOT.FIELD(13,""Region"",""P1"");;GET.PIVOT.FIELD(14,""Region"",""P1"");;GET.PIVOT.FIELD(15,""Region"",""P1"");;GET.PIVOT.FIELD(16,""Region"",""P1"");;GET.PIVOT.FIELD(17,""Region"",""P1"")"
    Ask_ "GET.PIVOT.FIELD(1,""Sum of Sales"",""P1"");;GET.PIVOT.FIELD(2,""Sum of Sales"",""P1"");;GET.PIVOT.FIELD(3,""Sum of Sales"",""P1"");;GET.PIVOT.FIELD(4,""Sum of Sales"",""P1"");;GET.PIVOT.FIELD(5,""Sum of Sales"",""P1"");;GET.PIVOT.FIELD(6,""Sum of Sales"",""P1"");;GET.PIVOT.FIELD(7,""Sum of Sales"",""P1"");;GET.PIVOT.FIELD(8,""Sum of Sales"",""P1"");;GET.PIVOT.FIELD(9,""Sum of Sales"",""P1"");;GET.PIVOT.FIELD(10,""Sum of Sales"",""P1"");;GET.PIVOT.FIELD(11,""Sum of Sales"",""P1"");;GET.PIVOT.FIELD(12,""Sum of Sales"",""P1"");;GET.PIVOT.FIELD(13,""Sum of Sales"",""P1"");;GET.PIVOT.FIELD(14,""Sum of Sales"",""P1"");;GET.PIVOT.FIELD(15,""Sum of Sales"",""P1"");;GET.PIVOT.FIELD(16,""Sum of Sales"",""P1"");;GET.PIVOT.FIELD(17,""Sum of Sales"",""P1"")"
    Ask_ "GET.PIVOT.FIELD(1,""Year"",""P1"");;GET.PIVOT.FIELD(2,""Year"",""P1"");;GET.PIVOT.FIELD(3,""Year"",""P1"");;GET.PIVOT.FIELD(4,""Year"",""P1"");;GET.PIVOT.FIELD(5,""Year"",""P1"");;GET.PIVOT.FIELD(6,""Year"",""P1"");;GET.PIVOT.FIELD(7,""Year"",""P1"");;GET.PIVOT.FIELD(8,""Year"",""P1"");;GET.PIVOT.FIELD(9,""Year"",""P1"");;GET.PIVOT.FIELD(10,""Year"",""P1"");;GET.PIVOT.FIELD(11,""Year"",""P1"");;GET.PIVOT.FIELD(12,""Year"",""P1"");;GET.PIVOT.FIELD(13,""Year"",""P1"");;GET.PIVOT.FIELD(14,""Year"",""P1"");;GET.PIVOT.FIELD(15,""Year"",""P1"");;GET.PIVOT.FIELD(16,""Year"",""P1"");;GET.PIVOT.FIELD(17,""Year"",""P1"")"
    Ask_ "GET.PIVOT.FIELD(1,""Day"",""P1"");;GET.PIVOT.FIELD(2,""Day"",""P1"");;GET.PIVOT.FIELD(3,""Day"",""P1"");;GET.PIVOT.FIELD(4,""Day"",""P1"");;GET.PIVOT.FIELD(5,""Day"",""P1"");;GET.PIVOT.FIELD(6,""Day"",""P1"");;GET.PIVOT.FIELD(7,""Day"",""P1"");;GET.PIVOT.FIELD(8,""Day"",""P1"");;GET.PIVOT.FIELD(9,""Day"",""P1"");;GET.PIVOT.FIELD(10,""Day"",""P1"");;GET.PIVOT.FIELD(11,""Day"",""P1"");;GET.PIVOT.FIELD(12,""Day"",""P1"");;GET.PIVOT.FIELD(13,""Day"",""P1"");;GET.PIVOT.FIELD(14,""Day"",""P1"");;GET.PIVOT.FIELD(15,""Day"",""P1"");;GET.PIVOT.FIELD(16,""Day"",""P1"");;GET.PIVOT.FIELD(17,""Day"",""P1"")"
    Ask_ "GET.PIVOT.FIELD(1,""Sales"",""P1"");;GET.PIVOT.FIELD(2,""Sales"",""P1"");;GET.PIVOT.FIELD(3,""Sales"",""P1"");;GET.PIVOT.FIELD(4,""Sales"",""P1"");;GET.PIVOT.FIELD(5,""Sales"",""P1"");;GET.PIVOT.FIELD(6,""Sales"",""P1"");;GET.PIVOT.FIELD(7,""Sales"",""P1"");;GET.PIVOT.FIELD(8,""Sales"",""P1"");;GET.PIVOT.FIELD(9,""Sales"",""P1"");;GET.PIVOT.FIELD(10,""Sales"",""P1"");;GET.PIVOT.FIELD(11,""Sales"",""P1"");;GET.PIVOT.FIELD(12,""Sales"",""P1"");;GET.PIVOT.FIELD(13,""Sales"",""P1"");;GET.PIVOT.FIELD(14,""Sales"",""P1"");;GET.PIVOT.FIELD(15,""Sales"",""P1"");;GET.PIVOT.FIELD(16,""Sales"",""P1"");;GET.PIVOT.FIELD(17,""Sales"",""P1"")"
    Ask_ "GET.PIVOT.FIELD(4);;GET.PIVOT.FIELD(15);;GET.PIVOT.FIELD(4,""Nope"",""P1"")"
    Ask_ "GET.PIVOT.FIELD(4);;GET.PIVOT.FIELD(15)", "A8"
    FieldFacts = Done
End Function

Function ItemFacts() As String
    Ask_ "GET.PIVOT.ITEM(1,""South"",""Region"",""P1"");;GET.PIVOT.ITEM(2,""South"",""Region"",""P1"");;GET.PIVOT.ITEM(3,""South"",""Region"",""P1"");;GET.PIVOT.ITEM(4,""South"",""Region"",""P1"");;GET.PIVOT.ITEM(5,""South"",""Region"",""P1"");;GET.PIVOT.ITEM(6,""South"",""Region"",""P1"");;GET.PIVOT.ITEM(7,""South"",""Region"",""P1"");;GET.PIVOT.ITEM(8,""South"",""Region"",""P1"");;GET.PIVOT.ITEM(9,""South"",""Region"",""P1"");;GET.PIVOT.ITEM(10,""South"",""Region"",""P1"")"
    Ask_ "GET.PIVOT.ITEM(1,""Nope"",""Region"",""P1"");;GET.PIVOT.ITEM(9)"
    Ask_ "GET.PIVOT.ITEM(1);;GET.PIVOT.ITEM(9)", "A8"
    Ask_ "GET.PIVOT.ITEM(9)", "B8"
    ItemFacts = Done
End Function
