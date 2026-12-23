Option Explicit

' A text file beside the workbook, a line for each argument.
Function NewFile(name As String, ParamArray lines() As Variant) As String
    Dim f As Integer, i As Long
    NewFile = ThisWorkbook.Path & "\" & name
    f = FreeFile
    Open NewFile For Output As #f
    For i = 0 To UBound(lines)
        Print #f, lines(i)
    Next
    Close #f
End Function

' A text without the place of the workbook.
Function Here(ByVal text As String) As String
    Here = Replace(text, ThisWorkbook.Path & "\", "~")
End Function

Sub Cells_(ws As Worksheet, place As String)
    Dim c As Range, s As String
    For Each c In ws.Range(place).Cells
        s = s & Show(c.Value) & ";"
    Next
    T s
End Sub

' What the recorder writes for a text file.
Function Recorded() As String
    Dim ws As Worksheet, file As String, t As QueryTable
    On Error Resume Next
    Set ws = Fresh
    file = NewFile("names.txt", "Name" & vbTab & "Units" & vbTab & "Day", "Ann" & vbTab & "3" & vbTab & "01.02.2024", "Bob" & vbTab & "4,5" & vbTab & "02.02.2024")
    With ActiveSheet.QueryTables.Add(Connection:="TEXT;" & file, Destination:=Range("$B$2"))
        .Name = "names"
        .FieldNames = True
        .RowNumbers = False
        .FillAdjacentFormulas = False
        .PreserveFormatting = True
        .RefreshOnFileOpen = False
        .RefreshStyle = xlInsertDeleteCells
        .SavePassword = False
        .SaveData = True
        .AdjustColumnWidth = True
        .RefreshPeriod = 0
        .TextFilePromptOnRefresh = False
        .TextFilePlatform = 1252
        .TextFileStartRow = 1
        .TextFileParseType = xlDelimited
        .TextFileTextQualifier = xlTextQualifierDoubleQuote
        .TextFileConsecutiveDelimiter = False
        .TextFileTabDelimiter = True
        .TextFileSemicolonDelimiter = False
        .TextFileCommaDelimiter = False
        .TextFileSpaceDelimiter = False
        .TextFileColumnDataTypes = Array(1, 1, 1)
        .TextFileTrailingMinusNumbers = True
        .Refresh BackgroundQuery:=False
    End With
    Er
    Cells_ ws, "B2:D4"
    P ws.QueryTables.Count
    Set t = ws.QueryTables(1): Er
    Ps t.Name, t.ResultRange, t.Destination, t.QueryType, TypeName(t.WorkbookConnection), t.WorkbookConnection.Name
    P Here(t.Connection)
    P ActiveWorkbook.Connections.Count
    P ws.Names.Count
    P ws.QueryTables("names").Name: Er
    P ws.QueryTables("nothing").Name: Er
    P ws.QueryTables(2).Name: Er
    ' The file changes, and the cells with it.
    file = NewFile("names.txt", "Name" & vbTab & "Units" & vbTab & "Day", "Ann" & vbTab & "7" & vbTab & "01.02.2024")
    P t.Refresh(False): Er
    Cells_ ws, "B2:D4"
    P t.ResultRange
    t.Delete: Er
    P ws.QueryTables.Count
    P ActiveWorkbook.Connections.Count
    Cells_ ws, "B2:D3"
    P t.Name: Er
    Recorded = Done()
End Function

' What a new one is set to before and after it is filled.
Function Defaults() As String
    Dim ws As Worksheet, file As String, t As QueryTable, i As Long
    On Error Resume Next
    Set ws = Fresh
    file = NewFile("list.csv", "a;b", "1;2")
    Set t = ws.QueryTables.Add("TEXT;" & file, ws.Range("A1")): Er
    P ws.QueryTables.Count
    P ActiveWorkbook.Connections.Count
    For i = 1 To 2
        Q t, "Name", "FieldNames", "RowNumbers", "FillAdjacentFormulas", "HasAutoFormat", "RefreshOnFileOpen", "Refreshing", "FetchedRowOverflow", "BackgroundQuery", "RefreshStyle", "EnableRefresh", "SavePassword", "Destination", "ResultRange", "SaveData", "EnableEditing", "PreserveColumnInfo", "PreserveFormatting", "AdjustColumnWidth", "MaintainConnection", "RefreshPeriod", "RobustConnect", "QueryType"
        Q t, "TextFilePlatform", "TextFileStartRow", "TextFileParseType", "TextFileTextQualifier", "TextFileConsecutiveDelimiter", "TextFileTabDelimiter", "TextFileSemicolonDelimiter", "TextFileCommaDelimiter", "TextFileSpaceDelimiter", "TextFileOtherDelimiter", "TextFileColumnDataTypes", "TextFileFixedColumnWidths", "TextFilePromptOnRefresh", "TextFileDecimalSeparator", "TextFileThousandsSeparator", "TextFileTrailingMinusNumbers", "TextFileVisualLayout"
        Q t, "CommandText", "CommandType", "Sql", "PostText", "Parameters", "Recordset", "ListObject", "Sort", "WebSelectionType", "WebFormatting", "WebTables", "WebPreFormattedTextToColumns", "WebSingleBlockTextImport", "WebDisableDateRecognition", "WebConsecutiveDelimitersAsOne", "WebDisableRedirections", "EditWebPage", "SourceConnectionFile", "SourceDataFile"
        If i = 1 Then t.TextFileSemicolonDelimiter = True: P t.Refresh(False): Er
    Next
    Cells_ ws, "A1:B2"
    Defaults = Done()
End Function

' Fields of given widths, kinds of columns, rows left out.
Function Fixed() As String
    Dim ws As Worksheet, file As String
    On Error Resume Next
    Set ws = Fresh
    file = NewFile("fixed.txt", "nothing", "ab  00112/31/2023x", "cde 00201/02/2024y")
    With ws.QueryTables.Add("TEXT;" & file, ws.Range("A1"))
        .TextFileStartRow = 2
        .TextFileParseType = xlFixedWidth
        .TextFileFixedColumnWidths = Array(4, 3, 10)
        .TextFileColumnDataTypes = Array(xlGeneralFormat, xlTextFormat, xlMDYFormat, xlSkipColumn)
        Ps .TextFileParseType, .TextFileFixedColumnWidths, .TextFileColumnDataTypes
        P .Refresh(False): Er
        P .ResultRange
    End With
    Cells_ ws, "A1:D2"
    With ws.QueryTables.Add("TEXT;" & ThisWorkbook.Path & "\none.txt", ws.Range("F1"))
        P .Refresh(False): Er
        P .ResultRange: Er
    End With
    P ws.QueryTables.Count
    ws.QueryTables.Add "TEXT", ws.Range("H1"): Er
    ws.QueryTables.Add "nonsense", ws.Range("H1"): Er
    ws.QueryTables.Add "", ws.Range("H1"): Er
    P ws.QueryTables.Count
    Fixed = Done()
End Function

' Connections of all kinds, none of them opened.
Function Connected() As String
    Dim c As WorkbookConnection, wb As Workbook
    On Error Resume Next
    Set wb = ThisWorkbook
    Do While wb.Connections.Count > 0: wb.Connections(1).Delete: Loop
    Err.Clear
    Set c = wb.Connections.Add2("Sales", "of the year", "OLEDB;Provider=SQLOLEDB;Data Source=nowhere;Initial Catalog=Shop", "SELECT * FROM Sales", xlCmdSql): Er
    Ps c.Name, c.Description, c.Type, c.RefreshWithRefreshAll, c.InModel, TypeName(c.Parent)
    Q c, "OLEDBConnection", "ODBCConnection", "TextConnection", "WorksheetDataConnection", "ModelConnection", "DataFeedConnection", "Ranges", "ModelTables"
    P c.Ranges.Count
    Q c.OLEDBConnection, "Connection", "CommandText", "CommandType", "BackgroundQuery", "EnableRefresh", "RefreshOnFileOpen", "RefreshPeriod", "SavePassword", "MaintainConnection", "RobustConnect", "SourceConnectionFile", "SourceDataFile", "AlwaysUseConnectionFile", "ServerCredentialsMethod", "ServerSSOApplicationID", "OLAP", "IsConnected", "Refreshing", "RefreshDate", "UseLocalConnection", "LocalConnection", "MaxDrillthroughRecords", "RetrieveInOfficeUILang", "ServerFillColor", "LocaleID"
    c.OLEDBConnection.CommandText = Array("SELECT Region, ", "Units FROM Sales"): Er
    P c.OLEDBConnection.CommandText
    c.OLEDBConnection.CommandType = xlCmdTable: P c.OLEDBConnection.CommandType
    c.OLEDBConnection.Connection = "OLEDB;Provider=SQLOLEDB;Data Source=elsewhere": Er
    P c.OLEDBConnection.Connection
    c.OLEDBConnection.RefreshPeriod = 15: P c.OLEDBConnection.RefreshPeriod
    c.OLEDBConnection.RefreshOnFileOpen = True: P c.OLEDBConnection.RefreshOnFileOpen
    c.OLEDBConnection.BackgroundQuery = False: P c.OLEDBConnection.BackgroundQuery
    c.Name = "Turnover": P wb.Connections("turnover").Name: Er
    c.Description = "new": P c.Description
    Set c = wb.Connections.Add2("Sales", "", "ODBC;DSN=nothing;UID=me", "SELECT 1", xlCmdSql): Er
    Ps c.Name, c.Type, c.Description
    Q c.ODBCConnection, "Connection", "CommandText", "CommandType", "BackgroundQuery", "RefreshOnFileOpen", "RefreshPeriod", "SavePassword", "SourceData"
    Set c = wb.Connections.Add2("Sales", "", "OLEDB;Provider=SQLOLEDB;Data Source=nowhere", "a", xlCmdTable): Er
    P c.Name
    Set c = wb.Connections.Add2("File", "", "TEXT;" & ThisWorkbook.Path & "\names.txt", ""): Er
    Ps c.Name, c.Type
    Q c.TextConnection, "TextFileHeaderRow", "TextFileColumnDataTypes", "TextFileCommaDelimiter", "TextFileTabDelimiter", "TextFileParseType", "TextFilePlatform", "TextFilePromptOnRefresh", "TextFileStartRow", "TextFileTextQualifier"
    P Here(c.TextConnection.Connection)
    Set c = Nothing
    Set c = wb.Connections.Add2("Page", "", "URL;http://localhost/none.htm", ""): Er
    Ps c.Name, c.Type
    Set c = Nothing
    Set c = wb.Connections.Add2("Odd", "", "nonsense", ""): Er
    P c Is Nothing
    P wb.Connections.Count
    P wb.Connections(1).Name
    P wb.Connections("nothing").Name: Er
    P wb.Connections(99).Name: Er
    wb.Connections("File").Delete: Er
    P wb.Connections.Count
    Connected = Done()
End Function

' Queries of Power Query, first alone, then loaded as the recorder writes it.
Function Powered() As String
    Dim ws As Worksheet, w As WorkbookQuery, wb As Workbook, t As Object
    On Error Resume Next
    Set wb = ThisWorkbook
    Set ws = Fresh
    Do While wb.Connections.Count > 0: wb.Connections(1).Delete: Loop
    Err.Clear
    P wb.Queries.Count
    Set w = wb.Queries.Add(Name:="Numbers", Formula:="let" & vbCrLf & "    Source = #table({""A"", ""B""}, {{1, ""x""}, {2, ""y""}})" & vbCrLf & "in" & vbCrLf & "    Source"): Er
    Ps w.Name, w.Formula, w.Description, wb.Queries.Count, wb.Connections.Count
    wb.Queries.Add "numbers", "let a = 1 in a": Er
    wb.Queries.Add "Broken", "let a = in": Er
    wb.Queries.Add "", "1": Er
    P wb.Queries.Count
    P wb.Queries("Numbers").Name: Er
    P wb.Queries("none").Name: Er
    P wb.Queries(9).Name: Er
    P wb.Queries.FastCombine: Er
    w.Description = "two rows": P w.Description
    With ActiveSheet.ListObjects.Add(SourceType:=0, Source:="OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Numbers;Extended Properties=""""", Destination:=Range("$B$2")).QueryTable
        Er
        .CommandType = xlCmdSql
        .CommandText = Array("SELECT * FROM [Numbers]")
        .RowNumbers = False
        .FillAdjacentFormulas = False
        .PreserveFormatting = True
        .RefreshOnFileOpen = False
        .BackgroundQuery = True
        .RefreshStyle = xlInsertDeleteCells
        .SavePassword = False
        .SaveData = True
        .AdjustColumnWidth = True
        .RefreshPeriod = 0
        .PreserveColumnInfo = True
        Ps .ListObject.Name, .ListObject.Range, .ListObject.SourceType, ws.QueryTables.Count, ws.ListObjects.Count
        .ListObject.DisplayName = "Numbers_2"
        Er
        P .Refresh(False)
        Er
    End With
    Cells_ ws, "B2:C4"
    Set t = ws.ListObjects(1)
    Ps t.Name, t.Range, t.SourceType, t.QueryTable.QueryType, t.QueryTable.ResultRange, t.QueryTable.Destination
    Q t.QueryTable, "Name", "Connection", "CommandText", "CommandType", "BackgroundQuery", "RefreshStyle", "FieldNames", "ListObject", "WorkbookConnection"
    P wb.Connections.Count
    Ps wb.Connections(1).Name, wb.Connections(1).Description, wb.Connections(1).Type, wb.Connections(1).Ranges.Count, wb.Connections(1).Ranges(1)
    w.Formula = "let Source = #table({""A"", ""B""}, {{7, ""z""}}) in Source": Er
    t.QueryTable.Refresh False: Er
    Cells_ ws, "B2:C4"
    P t.Range
    w.Name = "Digits": Er
    Ps wb.Connections(1).Name, t.Name
    wb.Connections(1).Refresh: Er
    w.Refresh: Er
    w.Delete: Er
    Ps wb.Queries.Count, wb.Connections.Count, ws.ListObjects.Count
    P ws.ListObjects(1).SourceType: Er
    Powered = Done()
End Function
