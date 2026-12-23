using FreeSlate.Xlsx;

namespace XlsxCheck.Vba;

// What macros fetch from outside: text files as the recorder writes it, queries, connections.
public sealed partial class DrawnSteps
{
    partial void Queries()
    {
        var (told, at) = Ran("""
                Dim t As QueryTable, i As Long
                Open "C:\list.csv" For Output As #1
                Print #1, "Region;Units": Print #1, "North;3": Print #1, "South;4"
                Close #1
                With ActiveSheet.QueryTables.Add(Connection:="TEXT;C:\list.csv", Destination:=Range("$F$1"))
                    .Name = "sales"
                    .FieldNames = True
                    .RowNumbers = False
                    .RefreshStyle = xlInsertDeleteCells
                    .AdjustColumnWidth = True
                    .TextFilePlatform = 1252
                    .TextFileStartRow = 1
                    .TextFileParseType = xlDelimited
                    .TextFileTextQualifier = xlTextQualifierDoubleQuote
                    .TextFileSemicolonDelimiter = True
                    .TextFileColumnDataTypes = Array(1, 1)
                    .Refresh BackgroundQuery:=False
                End With
                Set t = ActiveSheet.QueryTables(1)
                One = Told(t.Name, t.ResultRange.Address, Range("F3").Value, Range("G3").Value, ActiveWorkbook.Connections.Count, ActiveWorkbook.Connections(1).Name, t.WorkbookConnection.Type)
                Open "C:\list.csv" For Output As #1
                Print #1, "Region;Units": Print #1, "West;9"
                Close #1
                ActiveWorkbook.RefreshAll
                One = One & "|" & Told(t.ResultRange.Address, Range("F2").Value, Range("G2").Value, IsEmpty(Range("F3").Value))
            """);
        Is("a text file fetched twice", "sales|$F$1:$G$3|South|4|1|list|4|$F$1:$G$2|West|9|Wahr", told);
        Is("its table in the file", "sales F1:G2 Text", string.Join("; ", Saved(at.Book).QueryTables.Select(q => $"{q.Name} {q.Range} {q.Connection?.Kind}")));
        at.Book.History.Undo();
        Is("undone", "0 0", $"{First(at.Book).QueryTables.Count} {at.Book.Connections.Count}");

        (told, at) = Ran("""
                Dim q As WorkbookQuery, c As WorkbookConnection
                Set q = ActiveWorkbook.Queries.Add("Numbers", "let Source = #table({""A"", ""B""}, {{1, ""x""}}) in Source", "a row")
                One = Told(ActiveWorkbook.Queries.Count, ActiveWorkbook.Queries("Numbers").Description, Left(q.Formula, 3))
                Set c = ActiveWorkbook.Connections.Add2("Shop", "sales", "OLEDB;Provider=None;Data Source=nowhere", "SELECT * FROM Sales", xlCmdSql)
                c.OLEDBConnection.CommandText = Array("SELECT ", "Units FROM Sales")
                One = One & "|" & Told(c.Name, c.Type, c.OLEDBConnection.CommandText, c.Ranges.Count)
                On Error Resume Next
                ActiveSheet.QueryTables.Add "nonsense", Range("H1")
                One = One & "|" & Err.Number & "|" & ActiveSheet.QueryTables.Count: Err.Clear
                ActiveSheet.QueryTables.Add("TEXT;C:\none.txt", Range("H1")).Refresh
                One = One & "|" & Err.Number & "|" & ActiveSheet.QueryTables.Count
            """);
        Is("a query, a connection, what fails", "1|a row|let|Shop|1|SELECT Units FROM Sales|0|1004|0|1004|1", told);

        // As the recorder writes a pivot table over a query.
        (told, at) = Ran("""
                Dim p As PivotTable, rows As String
                rows = "let Source = #table(type table [Region = text, Units = number], {{""North"", 3}, {""South"", 4}, {""North"", 5}}) in Source"
                ActiveWorkbook.Queries.Add "Sales", rows
                ActiveWorkbook.Connections.Add2 "Query - Sales", "", "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Sales", "SELECT * FROM [Sales]", 2
                Set p = ActiveWorkbook.PivotCaches.Create(SourceType:=xlExternal, SourceData:=ActiveWorkbook.Connections("Query - Sales"), Version:=6) _
                    .CreatePivotTable(TableDestination:=Range("K3"), TableName:="Sums")
                p.PivotFields("Region").Orientation = xlRowField
                p.AddDataField p.PivotFields("Units"), "Total", xlSum
                One = Told(p.PivotCache.SourceType, p.PivotCache.WorkbookConnection.Name, p.TableRange1.Address, Range("K4").Value, Range("L4").Value)
                ActiveWorkbook.Queries("Sales").Formula = Replace(rows, "South", "West")
                p.PivotCache.Refresh
                One = One & "|" & Told(Range("K5").Value, Range("L5").Value)
            """);
        Is("a pivot table over a query", "2|Query - Sales|$K$3:$L$6|North|8|West|4", told);
    }
}
