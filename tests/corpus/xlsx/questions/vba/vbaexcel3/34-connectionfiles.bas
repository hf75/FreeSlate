' Files that describe connections: what is written into them, and what a workbook takes from them.
Option Explicit

Private said As String

' What was said since the last time.
Private Function Told() As String
    Told = said
    said = ""
End Function

Private Sub W(ParamArray a())
    Dim i, s
    For i = LBound(a) To UBound(a)
        If IsObject(a(i)) Then
            s = s & " <" & TypeName(a(i)) & ">"
        ElseIf IsArray(a(i)) Then
            s = s & " array"
        ElseIf IsError(a(i)) Then
            s = s & " " & CStr(a(i))
        ElseIf IsEmpty(a(i)) Then
            s = s & " empty"
        ElseIf VarType(a(i)) = vbDouble Then
            s = s & " D" & Round(a(i), 2)
        ElseIf VarType(a(i)) = vbBoolean Then
            s = s & IIf(a(i), " yes", " no")
        Else
            s = s & " " & Left(TypeName(a(i)), 1) & CStr(a(i))
        End If
    Next
    said = said & Mid(s, 2) & vbLf
End Sub

Private Sub E(what As String)
    If Err.Number <> 0 Then said = said & what & " E" & Err.Number & vbLf
    Err.Clear
End Sub

Private Function Own(name) As String
    Own = Environ$("TEMP") & "\freeslate-" & name & ".odc"
End Function

' The part of a file that tells of the connection, in one line without blanks between the elements.
Private Function Part(name) As String
    Dim f, t As String, a, b, line As String
    On Error Resume Next
    f = FreeFile
    Open Own(name) For Input As #f
    Do Until EOF(f)
        Line Input #f, line
        t = t & Trim(line)
    Loop
    Close #f
    a = InStr(t, "<odc:ConnectionString>"): b = InStr(t, "</odc:Connection>")
    Part = Mid(t, a, b - a)
    a = InStr(t, "<o:Name>"): b = InStr(t, "</o:DocumentProperties>")
    Part = Part & vbLf & "  " & IIf(InStr(t, "<o:Description>") > 0, "described, ", "") & Mid(t, a, b - a)
    a = InStr(t, "ODC."): Part = Part & vbLf & "  " & Mid(t, a, InStr(a, t, ">") - a)
End Function

Private Sub Tell(c As Object)
    Dim k As Object
    On Error Resume Next
    W c.Name, c.Description, c.Type, c.InModel
    If c.Type = 1 Then Set k = c.OLEDBConnection Else Set k = c.ODBCConnection
    W k.Connection: W k.CommandText, k.CommandType
    W Mid(k.SourceConnectionFile, InStrRev(k.SourceConnectionFile, "\") + 1), k.AlwaysUseConnectionFile, k.RefreshPeriod, k.RefreshOnFileOpen, k.SavePassword, k.BackgroundQuery, k.ServerCredentialsMethod, k.ServerSSOApplicationID
    If c.Type = 1 Then W k.MaintainConnection
    E "told"
End Sub

Public Function Kinds() As String
    Dim wb As Workbook, c As Object, n
    On Error Resume Next
    Set wb = Workbooks.Add
    For n = 1 To 5
        Set c = wb.Connections.Add2("Kind " & n, "Of kind " & n, "OLEDB;Provider=SQLOLEDB.1;Data Source=none", "What " & n, n): E "made"
        c.OLEDBConnection.SaveAsODC Own("k" & n), IIf(n = 2, "A <description> & more", ""), IIf(n = 3, "one two", ""): E "saved"
        said = said & n & ": " & Part("k" & n) & vbLf
    Next
    wb.Close False
    Set wb = Workbooks.Add
    For n = 1 To 5
        Set c = wb.Connections.AddFromFile(Own("k" & n)): E "added"
        Tell c
        Kill Own("k" & n)
    Next
    wb.Close False
    Kinds = Told()
End Function

Public Function Settings() As String
    Dim wb As Workbook, c As Object, n
    On Error Resume Next
    Set wb = Workbooks.Add
    Set c = wb.Connections.Add2("Set", "All of it", "OLEDB;Provider=SQLOLEDB.1;Data Source=none", "SELECT 1", 2)
    With c.OLEDBConnection
        .RefreshOnFileOpen = True: .RefreshPeriod = 15: .SavePassword = True: .BackgroundQuery = False: .MaintainConnection = False
        .ServerCredentialsMethod = 2: .ServerSSOApplicationID = "App <1>": .AlwaysUseConnectionFile = True: E "settings"
        .SaveAsODC Own("s1"): E "saved": W .SourceConnectionFile
        .ServerCredentialsMethod = 1: .ServerSSOApplicationID = "": .AlwaysUseConnectionFile = False: .SaveAsODC Own("s2"): E "saved"
        .SaveAsODC Environ$("TEMP") & "\freeslate-none\a.odc": E "no folder"
    End With
    For Each n In Array("s1", "s2")
        said = said & n & ": " & Part(n) & vbLf
        Set c = wb.Connections.AddFromFile(Own(n)): E "added": Tell c
        Kill Own(n)
    Next
    wb.Close False
    Settings = Told()
End Function

Public Function Drivers() As String
    Dim wb As Workbook, c As Object, q As Object, p As Object, n
    On Error Resume Next
    Set wb = Workbooks.Add
    Set c = wb.Connections.Add2("Lines", "", "ODBC;DSN=none;UID=me;", Array("SELECT *" & vbCrLf, "FROM T" & vbLf & "WHERE A<'x'"), 2): E "made"
    c.ODBCConnection.SaveAsODC Own("d1"), , "k": E "saved"
    Set q = wb.Worksheets(1).QueryTables.Add("ODBC;DSN=none", wb.Worksheets(1).Range("A1"), "SELECT * FROM T WHERE A=? AND B=?"): E "table"
    Set p = q.Parameters.Add("First", 4): p.SetParam 1, 5: Set p = q.Parameters.Add("Second", 12): p.SetParam 0, "Which one?": E "parameters"
    q.WorkbookConnection.Name = "Asked"
    q.SaveAsODC Own("d2"), "Of a table": E "table saved"
    For Each n In Array("d1", "d2")
        said = said & n & ": " & Part(n) & vbLf
        Set c = wb.Connections.AddFromFile(Own(n)): E "added": Tell c
        Kill Own(n)
    Next
    wb.Close False
    Drivers = Told()
End Function

Public Function Queries() As String
    Dim wb As Workbook, c As Object, n
    On Error Resume Next
    Set wb = Workbooks.Add
    wb.Queries.Add "Numbers", "let Source = #table({""A""}, {{1}, {2}}) in Source", "What it gives"
    wb.Queries.Add "Twice", "let Source = Table.Combine({Numbers, Numbers}) in Source"
    wb.Queries.Add "Other", "1"
    Set c = wb.Connections.Add2("Query - Twice", "By query", "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Twice;Extended Properties=""""", "SELECT * FROM [Twice]", 2): E "made"
    c.OLEDBConnection.SaveAsODC Own("q"): E "saved"
    wb.Close False
    Set wb = Workbooks.Add
    Set c = wb.Connections.AddFromFile(Own("q")): E "added"
    W c.Name, c.Type, c.OLEDBConnection.CommandText, c.OLEDBConnection.CommandType: W c.OLEDBConnection.Connection: W wb.Queries.Count
    For n = 1 To wb.Queries.Count: W wb.Queries(n).Name, wb.Queries(n).Description, wb.Queries(n).Formula: Next
    wb.Close False
    Kill Own("q")
    Queries = Told()
End Function
