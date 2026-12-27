' Each in a workbook of its own
' Which relationships Excel finds for a pivot table over tables of the data model, and the sets its connection knows.
Option Explicit

' Lays a table into the sheet and the data model: the columns' names, then the values by rows.
Private Sub Lay(at As Long, name As String, columns As Long, ParamArray a())
    Dim i As Long, ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(1)
    For i = LBound(a) To UBound(a)
        ws.Cells(1 + i \ columns, at + i Mod columns).Value = a(i)
    Next
    ws.ListObjects.Add(xlSrcRange, ws.Cells(1, at).Resize((UBound(a) + 1) \ columns, columns), , xlYes).Name = name
    ThisWorkbook.Connections.Add2 "WorksheetConnection_" & name, "", "WORKSHEET;" & ThisWorkbook.FullName, ThisWorkbook.name & "!" & name, 7, True, False
End Sub

' A pivot table with a field in the rows and the sum of another, whose relationships are looked for.
Private Sub Look(row As String, value As String, Optional second As String)
    Dim pt As PivotTable, cf As CubeField, r As Object, i As Long
    On Error Resume Next
    Set pt = ThisWorkbook.PivotCaches.Create(xlExternal, ThisWorkbook.Connections("ThisWorkbookDataModel"), 8).CreatePivotTable(ThisWorkbook.Worksheets.Add.Range("B3"), "Related", , 8): Er
    pt.CubeFields(row).Orientation = xlRowField: Er
    If second <> "" Then pt.CubeFields(second).Orientation = xlRowField: Er
    Set cf = pt.CubeFields.GetMeasure(value, xlSum, "Total"): Er
    pt.AddDataField cf: Er
    ThisWorkbook.Model.ModelRelationships.DetectRelationships pt: Er
    P ThisWorkbook.Model.ModelRelationships.Count
    For i = 1 To ThisWorkbook.Model.ModelRelationships.Count
        Set r = ThisWorkbook.Model.ModelRelationships(i)
        Ps r.ForeignKeyTable.Name & "." & r.ForeignKeyColumn.Name, r.PrimaryKeyTable.Name & "." & r.PrimaryKeyColumn.Name, r.Active
    Next
    Er
End Sub

Function By_Name() As String
    Lay 1, "Orders", 2, "City", "Amount", "Aix", 1, "Bonn", 2, "Aix", 3, "Cork", 4
    Lay 5, "Towns", 2, "City", "Country", "Aix", "FR", "Bonn", "DE", "Cork", "IE", "Dover", "UK"
    Look "[Towns].[Country]", "[Orders].[Amount]"
    By_Name = Done
End Function

Function By_Values() As String
    Lay 1, "Orders", 2, "Place", "Amount", "Aix", 1, "Bonn", 2, "Aix", 3, "Cork", 4
    Lay 5, "Towns", 2, "Town", "Country", "Aix", "FR", "Bonn", "DE", "Cork", "IE", "Dover", "UK"
    Look "[Towns].[Country]", "[Orders].[Amount]"
    By_Values = Done
End Function

Function With_Gaps() As String
    Lay 1, "Orders", 2, "City", "Amount", "Aix", 1, "Bonn", 2, "Aix", 3, "Essen", 4, "Cork", 5
    Lay 5, "Towns", 2, "City", "Country", "Aix", "FR", "Bonn", "DE", "Cork", "IE", "Dover", "UK"
    Look "[Towns].[Country]", "[Orders].[Amount]"
    With_Gaps = Done
End Function

Function With_Many_Gaps() As String
    Lay 1, "Orders", 2, "City", "Amount", "Aix", 1, "Graz", 2, "Hof", 3, "Essen", 4, "Fulda", 5
    Lay 5, "Towns", 2, "City", "Country", "Aix", "FR", "Bonn", "DE", "Cork", "IE", "Dover", "UK"
    Look "[Towns].[Country]", "[Orders].[Amount]"
    With_Many_Gaps = Done
End Function

Function Neither_Alone() As String
    Lay 1, "Orders", 2, "City", "Amount", "Aix", 1, "Bonn", 2, "Aix", 3, "Cork", 4
    Lay 5, "Towns", 2, "City", "Country", "Aix", "FR", "Bonn", "DE", "Bonn", "DE", "Cork", "UK"
    Look "[Towns].[Country]", "[Orders].[Amount]"
    Neither_Alone = Done
End Function

Function By_Numbers() As String
    Lay 1, "Orders", 3, "Id", "Town", "Amount", 1, 10, 100, 2, 11, 200, 3, 10, 300, 4, 12, 400
    Lay 5, "Towns", 3, "Id", "City", "People", 10, "Aix", 1, 11, "Bonn", 2, 12, "Cork", 3, 13, "Dover", 4
    Look "[Towns].[City]", "[Orders].[Amount]"
    By_Numbers = Done
End Function

Function By_Small_Numbers() As String
    Lay 1, "Orders", 3, "Id", "TownId", "Amount", 1, 1, 3, 2, 2, 2, 3, 1, 1, 4, 3, 3
    Lay 5, "Towns", 3, "Id", "City", "People", 1, "Aix", 4, 2, "Bonn", 3, 3, "Cork", 2, 4, "Dover", 1
    Look "[Towns].[City]", "[Orders].[Amount]"
    By_Small_Numbers = Done
End Function

Function Over_A_Third() As String
    Lay 1, "Orders", 2, "City", "Amount", "Aix", 1, "Bonn", 2, "Aix", 3, "Cork", 4
    Lay 5, "Towns", 2, "City", "Country", "Aix", "FR", "Bonn", "DE", "Cork", "IE", "Dover", "UK"
    Lay 9, "Lands", 2, "Country", "Money", "FR", "Franc", "DE", "Mark", "IE", "Pound", "UK", "Sterling"
    Look "[Lands].[Money]", "[Orders].[Amount]"
    Over_A_Third = Done
End Function

Function Three_Shown() As String
    Lay 1, "Orders", 2, "City", "Amount", "Aix", 1, "Bonn", 2, "Aix", 3, "Cork", 4
    Lay 5, "Towns", 2, "City", "Country", "Aix", "FR", "Bonn", "DE", "Cork", "IE", "Dover", "UK"
    Lay 9, "Lands", 2, "Country", "Money", "FR", "Franc", "DE", "Mark", "IE", "Pound", "UK", "Sterling"
    Look "[Lands].[Money]", "[Orders].[Amount]", "[Towns].[Country]"
    Three_Shown = Done
End Function

Function Two_Ways() As String
    Lay 1, "Orders", 3, "City", "Town", "Amount", "Aix", "Aix", 1, "Bonn", "Bonn", 2, "Aix", "Aix", 3, "Cork", "Cork", 4
    Lay 5, "Towns", 2, "City", "Country", "Aix", "FR", "Bonn", "DE", "Cork", "IE", "Dover", "UK"
    Look "[Towns].[Country]", "[Orders].[Amount]"
    Two_Ways = Done
End Function

Function Two_Keys() As String
    Lay 1, "Orders", 2, "City", "Amount", "Aix", 1, "Bonn", 2, "Aix", 3, "Cork", 4
    Lay 5, "Towns", 3, "Citi", "City", "Country", "Aix", "Aix", "FR", "Bonn", "Bonn", "DE", "Cork", "Cork", "IE", "Dover", "Dover", "UK"
    Look "[Towns].[Country]", "[Orders].[Amount]"
    Two_Keys = Done
End Function

Function Both_Alone() As String
    Lay 1, "Orders", 2, "City", "Amount", "Aix", 1, "Bonn", 2, "Cork", 4
    Lay 5, "Towns", 2, "City", "Country", "Aix", "FR", "Bonn", "DE", "Cork", "IE"
    Look "[Towns].[Country]", "[Orders].[Amount]"
    Both_Alone = Done
End Function

Function The_Other_Way() As String
    Lay 1, "Orders", 2, "City", "Amount", "Aix", 1, "Bonn", 2, "Dover", 3, "Cork", 4
    Lay 5, "Towns", 2, "City", "Country", "Aix", "FR", "Bonn", "DE", "Bonn", "IE", "Cork", "UK"
    Look "[Towns].[Country]", "[Orders].[Amount]"
    The_Other_Way = Done
End Function

Function Other_Letters() As String
    Lay 1, "Orders", 2, "City", "Amount", "AIX", 1, "bonn", 2, "aix", 3, "cork", 4
    Lay 5, "Towns", 2, "City", "Country", "Aix", "FR", "Bonn", "DE", "Cork", "IE", "Dover", "UK"
    Look "[Towns].[Country]", "[Orders].[Amount]"
    Other_Letters = Done
End Function

Function Nothing_Alike() As String
    Lay 1, "Orders", 2, "City", "Amount", "Aix", 1, "Bonn", 2, "Aix", 3, "Cork", 4
    Lay 5, "Towns", 2, "Colour", "Country", "red", "FR", "blue", "DE", "green", "IE", "black", "UK"
    Look "[Towns].[Country]", "[Orders].[Amount]"
    Nothing_Alike = Done
End Function

Function One_Table() As String
    Lay 1, "Orders", 2, "City", "Amount", "Aix", 1, "Bonn", 2, "Aix", 3, "Cork", 4
    Lay 5, "Towns", 2, "City", "Country", "Aix", "FR", "Bonn", "DE", "Cork", "IE", "Dover", "UK"
    Look "[Orders].[City]", "[Orders].[Amount]"
    One_Table = Done
End Function

Function Sets_Of_The_Connection() As String
    Dim pt As PivotTable, mc As Object, s As Object, c As Object
    On Error Resume Next
    Lay 1, "Orders", 2, "City", "Amount", "Aix", 1, "Bonn", 2, "Aix", 3, "Cork", 4
    Set pt = ThisWorkbook.PivotCaches.Create(xlExternal, ThisWorkbook.Connections("ThisWorkbookDataModel"), 8).CreatePivotTable(ThisWorkbook.Worksheets.Add.Range("B3"), "Sets", , 8): Er
    Set mc = ThisWorkbook.Connections("ThisWorkbookDataModel").ModelConnection: Er
    P mc.CalculatedMembers.Count: Er
    Set s = pt.CalculatedMembers.Add("[Some]", "{[Orders].[City].&[Aix], [Orders].[City].&[Cork]}", , 1): Er
    P mc.CalculatedMembers.Count: Er: P pt.CalculatedMembers.Count: Er
    Ps mc.CalculatedMembers(1).Name, mc.CalculatedMembers(1).Formula, mc.CalculatedMembers("[Some]").Type: Er
    P TypeName(mc.CalculatedMembers.Parent): Er: P TypeName(mc.CalculatedMembers(1).Parent): Er
    P s.FlattenHierarchies: Er: s.FlattenHierarchies = True: Er: P s.FlattenHierarchies: Er
    P s.HierarchizeDistinct: Er: s.HierarchizeDistinct = False: Er: P s.HierarchizeDistinct: Er
    Set s = mc.CalculatedMembers.Add("[Others]", "{[Orders].[City].&[Bonn]}", , 1): Er
    P mc.CalculatedMembers.Count: Er: P pt.CalculatedMembers.Count: Er
    mc.CalculatedMembers(1).Delete: Er: P mc.CalculatedMembers.Count: Er
    Set c = ThisWorkbook.Connections.Add2("Plain", "", "OLEDB;Provider=SQLOLEDB.1;Data Source=none", "SELECT 1", 2): Er
    P c.OLEDBConnection.CalculatedMembers.Count: Er
    c.OLEDBConnection.CalculatedMembers.Add "[Set]", "{[A].[B].&[C]}", , 1: Er
    Set c = ThisWorkbook.Connections.Add2("Cube", "", "OLEDB;Provider=MSOLAP;Data Source=none", "Sales", 1): Er
    P c.OLEDBConnection.CalculatedMembers.Count: Er
    Sets_Of_The_Connection = Done
End Function
