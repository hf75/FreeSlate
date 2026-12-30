using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Odf;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Databases;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>
/// Databases of OpenDocument (.odb), built here in code: how their tables, views, keys and remarks are read, what statements answer, how tables
/// are shown, bytes and pictures, databases that lie elsewhere, backups of Firebird, reports, forms, and what saving makes of the file. The answers of
/// the statements are those LibreOffice 26.8 gave with the same rows.
/// </summary>
public sealed partial class OdfDatabaseSteps : SmallSteps
{
    public override string Name => "odfdatabases";

    string at = "";

    public override void Run(string folder)
    {
        at = folder;
        Definitions();
        Statements();
        Looks();
        Picturing();
        Elsewhere();
        Backup();
        Damaged();
        Reports();
        Forms();
        Savings();
    }

    // ---------------------------------------------------------------- files

    const string Names = "xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" "
        + "xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" "
        + "xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" xmlns:number=\"urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0\" xmlns:form=\"urn:oasis:names:tc:opendocument:xmlns:form:1.0\" "
        + "xmlns:db=\"urn:oasis:names:tc:opendocument:xmlns:database:1.0\" xmlns:rpt=\"http://openoffice.org/2005/report\" xmlns:xlink=\"http://www.w3.org/1999/xlink\"";

    const string Embedded = "<db:data-source><db:connection-data><db:connection-resource xlink:href=\"sdbc:embedded:hsqldb\" xlink:type=\"simple\"/></db:connection-data></db:data-source>";

    /// <summary>The properties of a database of HSQLDB, which make it one of version 1.8.</summary>
    const string Properties = "#HSQL Database Engine 1.8.0.10\nhsqldb.script_format=0\nhsqldb.cache_file_scale=1\nmodified=no\nversion=1.8.0\nhsqldb.cache_version=1.7.0\nhsqldb.compatible_version=1.8.0\n";

    static string Xml(string text) => text.Replace("&", "&amp;", StringComparison.Ordinal).Replace("<", "&lt;", StringComparison.Ordinal).Replace("\"", "&quot;", StringComparison.Ordinal).Replace("\n", "&#x0a;", StringComparison.Ordinal);

    /// <summary>A database file: what its content says, the styles of that, and its other files.</summary>
    static byte[] Base(string content, string styles = "", params (string Name, byte[] Bytes)[] files)
    {
        var writer = new OdfPackageWriter("application/vnd.oasis.opendocument.base");
        writer.Add("content.xml", "text/xml", Encoding.UTF8.GetBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document-content {Names} office:version=\"1.3\"><office:automatic-styles>{styles}</office:automatic-styles>"
            + $"<office:body><office:database>{content}</office:database></office:body></office:document-content>"));
        foreach (var (name, bytes) in files)
            writer.Add(name, name.EndsWith(".xml", StringComparison.Ordinal) ? "text/xml" : "", bytes);
        return writer.ToArray();
    }

    /// <summary>A file with a database of HSQLDB whose rows stand in its script.</summary>
    static byte[] Hsql(string script, string content = "", string styles = "", params (string Name, byte[] Bytes)[] files) => Base(Embedded + content, styles, [("database/properties", Encoding.ASCII.GetBytes(Properties)), ("database/script", Script(script)), .. files]);

    /// <summary>A script in the letters HSQLDB writes: those beyond ASCII by their numbers.</summary>
    static byte[] Script(string script) => Encoding.ASCII.GetBytes(string.Concat(script.Select(c => c < 128 ? c.ToString() : "\\u" + ((int)c).ToString("x4", CultureInfo.InvariantCulture))));

    static string Said(object? value) => value switch
    {
        null => "~", string text => text, bool logical => logical ? "true" : "false", decimal number => number.ToString(CultureInfo.InvariantCulture), double real => real.ToString("0.##############E+0", CultureInfo.InvariantCulture) is var small && Math.Abs(real) is > 1e15 ? small : real.ToString("0.##########", CultureInfo.InvariantCulture),
        DateTime moment => moment.ToString(moment.TimeOfDay == TimeSpan.Zero ? "yyyy-MM-dd" : "yyyy-MM-dd HH:mm:ss.FFF", CultureInfo.InvariantCulture), TimeSpan time => time.ToString("hh\\:mm\\:ss", CultureInfo.InvariantCulture), byte[] bytes => Convert.ToHexString(bytes), _ => value.ToString()!,
    };

    /// <summary>Rows as a line: values with a bar between them, rows with a stroke.</summary>
    static string Said(DatabaseRows rows) => string.Join(" / ", rows.Rows.Select(r => string.Join("|", r.Select(Said))));

    static string Shown(Worksheet sheet) => sheet.UsedRange is { } used
        ? string.Join(" / ", Enumerable.Range(0, used.LastRow + 1).Select(r => string.Join("|", Enumerable.Range(0, used.LastColumn + 1).Select(c => sheet.Text(r, c))))) : "";

    // ---------------------------------------------------------------- definitions

    /// <summary>What the file says of its tables beside their rows.</summary>
    void Definitions()
    {
        const string Script = """
            SET DATABASE COLLATION "Latin1_General"
            CREATE SCHEMA PUBLIC AUTHORIZATION DBA
            CREATE SEQUENCE "SEQ" AS INTEGER START WITH 7
            CREATE MEMORY TABLE "People"("ID" INTEGER GENERATED BY DEFAULT AS IDENTITY(START WITH 0) NOT NULL PRIMARY KEY,"Name" VARCHAR(50) NOT NULL,"Town" VARCHAR(30) DEFAULT 'Ulm',"Since" TIMESTAMP DEFAULT CURRENT_TIMESTAMP)
            CREATE UNIQUE INDEX "byName" ON "People"("Name")
            CREATE MEMORY TABLE "Orders"("ID" INTEGER NOT NULL,"Line" SMALLINT NOT NULL,"Who" INTEGER,"Sum" DECIMAL(10,2),CONSTRAINT "SYS_PK" PRIMARY KEY("ID","Line"),CONSTRAINT "who" FOREIGN KEY("Who") REFERENCES "People"("ID") ON DELETE CASCADE ON UPDATE SET NULL)
            ALTER TABLE "People" ALTER COLUMN "ID" RESTART WITH 12
            ALTER TABLE "Orders" ADD COLUMN "Paid" BOOLEAN DEFAULT FALSE NOT NULL
            CREATE VIEW "Big" ("ID","Sum") AS SELECT "ID", "Sum" FROM "Orders" WHERE "Sum" > 5
            CREATE USER SA PASSWORD ""
            GRANT DBA TO SA
            SET SCHEMA PUBLIC
            INSERT INTO "People" VALUES(3,'Bär','Ulm',NULL)
            INSERT INTO "People" VALUES(4,'O''Hara',NULL,'2020-02-29 13:45:10.250000000')
            INSERT INTO "Orders" VALUES(1,1,3,10.50,TRUE)
            INSERT INTO "Orders" VALUES(1,2,4,1.00,FALSE)
            """;
        const string Content = """
            <db:queries><db:query db:name="Towns" db:description="where they live" db:command="SELECT &quot;Name&quot;, &quot;Town&quot; FROM &quot;People&quot;;"/>
            <db:query-collection db:name="Sums"><db:query-collection db:name="By person"><db:query db:name="All" db:command="SELECT &quot;P&quot;.&quot;Name&quot;, SUM(&quot;B&quot;.&quot;Sum&quot;) AS &quot;S&quot; FROM &quot;People&quot; &quot;P&quot;, &quot;Orders&quot; &quot;B&quot; WHERE &quot;B&quot;.&quot;Who&quot; = &quot;P&quot;.&quot;ID&quot; AND &quot;P&quot;.&quot;ID&quot; &lt;= :most GROUP BY &quot;P&quot;.&quot;Name&quot;"/></db:query-collection></db:query-collection></db:queries>
            <db:table-representations><db:table-representation db:name="People" db:description="who buys"><db:columns><db:column db:name="Name" db:description="of one who buys"/></db:columns></db:table-representation></db:table-representations>
            """;
        var book = Workbook.Open(Hsql(Script, Content));
        var data = book.Database!;
        Is("where the data lie", ("sdbc:embedded:hsqldb", true, WorkbookFormat.Database), (data.Address, data.IsEmbedded, book.Format));
        Is("the tables and their sheets", "People@People,Orders@Orders,Big@", string.Join(",", data.Tables.Select(t => $"{t.Name}@{t.Sheet?.Name}")));
        static string Column(DatabaseColumn c) => $"{c.Name}:{c.Type}{(c.Length > 0 ? c.Length : "")}{(c.Digits > 0 ? "," + c.Digits : "")}{(c.IsKey ? " key" : "")}{(c.IsRequired ? " must" : "")}{(c.IsCounted ? " counts" : "")}{(c.Default != null ? " =" + c.Default : "")}{(c.Description != null ? " (" + c.Description + ")" : "")}";
        Is("the columns of a table", "ID:Whole key must counts, Name:Text50 must (of one who buys), Town:Text30 ='Ulm', Since:Moment =CURRENT_TIMESTAMP", string.Join(", ", data.Tables[0].Columns.Select(Column)));
        Is("a key of two columns, and one added later", "ID:Whole key must, Line:Whole key must, Who:Whole, Sum:Decimal10,2, Paid:Logical must =FALSE", string.Join(", ", data.Tables[1].Columns.Select(Column)));
        Is("a relation", "Who -> People(ID) SetNull Cascade", string.Join("; ", data.Tables[1].Relations.Select(r => $"{string.Join(",", r.Columns)} -> {r.Table}({string.Join(",", r.TableColumns)}) {r.OnUpdate} {r.OnDelete}")));
        Is("a remark", "who buys", data.Tables[0].Description);
        Is("a view", ("SELECT \"ID\", \"Sum\" FROM \"Orders\" WHERE \"Sum\" > 5", "1|10.50"), (data.Tables[2].Statement, Said(data.Read("Big"))));
        Is("the queries", "Towns (where they live), Sums/By person/All ()", string.Join(", ", data.Queries.Select(q => $"{q.Name} ({q.Description})")));
        Is("a query", "Bär|Ulm / O'Hara|~", Said(data.Read("Towns")));
        Is("one that names a parameter, without it", "", Said(data.Read("Sums/By person/All")));
        data.Parameters["MOST"] = 3;
        Is("and with it", "Bär|10.50", Said(data.Read("Sums/By person/All")));
        Is("views and queries as queries of the workbook", "Big,Towns,Sums/By person/All", string.Join(",", book.Queries.Select(q => q.Name)));
        book.Sheets[0]["B2"] = "Bärbel";
        Is("what the sheets have now is asked", "Bärbel|Ulm / O'Hara|~", Said(data.Read("Towns")));
        Refused<FormatException>("a table there is not", () => data.Read("SELECT * FROM \"Nobody\""));
        Refused<FormatException>("a statement that is none", () => data.Read("SELECT FROM WHERE"));
        Is("another kind of workbook has no database", null, Workbook.Create("Sheet1").Database);
    }

    // ---------------------------------------------------------------- statements

    /// <summary>The rows the statements ask.</summary>
    const string Asked = """
        SET DATABASE COLLATION "Latin1_General"
        CREATE SCHEMA PUBLIC AUTHORIZATION DBA
        CREATE MEMORY TABLE "People"("ID" INTEGER NOT NULL PRIMARY KEY,"Name" VARCHAR(50),"Town" VARCHAR(50),"Price" DECIMAL(10,2),"Size" DOUBLE,"Day" DATE,"Time" TIME,"Seen" TIMESTAMP,"Yes" BOOLEAN,"Free" VARCHAR_IGNORECASE(50),"Short" CHAR(5),"GREAT" INTEGER)
        CREATE MEMORY TABLE "Orders"("ID" INTEGER NOT NULL PRIMARY KEY,"Who" INTEGER,"Count" INTEGER,"Sum" DECIMAL(10,2),"Day" DATE)
        SET SCHEMA PUBLIC
        INSERT INTO "People" VALUES(1,'Adler','Ulm',10.5,1.25,'2020-01-05','13:45:10','2020-01-05 13:45:10',TRUE,'Rot','ab',7)
        INSERT INTO "People" VALUES(2,'adler','Aalen',7.25,0.1,'2020-02-29','00:00:00','2020-02-29 00:00:00',FALSE,'ROT','abcde',5)
        INSERT INTO "People" VALUES(3,'Bär','Ulm',NULL,1.0E20,'2019-12-31','23:59:59','2019-12-31 23:59:59',NULL,'blau',NULL,-3)
        INSERT INTO "People" VALUES(4,'Bar',NULL,-3.33,-2.5,NULL,NULL,NULL,TRUE,NULL,'x',NULL)
        INSERT INTO "People" VALUES(5,'Zoë O''Hara','Essen',0,0.0,'2021-03-05','07:05:03','2021-03-05 07:05:03.25',FALSE,'Gelb','',0)
        INSERT INTO "People" VALUES(6,'Ba r','Essen',100,3.14159265358979,'2020-01-05','12:00:00','2020-01-05 12:00:00',TRUE,'grün','zz z',5)
        INSERT INTO "People" VALUES(7,'Ba-r','aalen',2.5,2.5,'1899-12-30','06:30:00','1970-01-01 00:00:00',TRUE,'Grün','-',12)
        INSERT INTO "People" VALUES(8,NULL,'Öhringen',1234567.89,1234567.891,'2020-10-10','18:00:00','2020-10-10 18:00:00',NULL,'','1',1)
        INSERT INTO "Orders" VALUES(10,1,3,10.5,'2020-01-10')
        INSERT INTO "Orders" VALUES(11,1,4,20.25,'2020-02-10')
        INSERT INTO "Orders" VALUES(12,2,5,1.1,'2020-01-20')
        INSERT INTO "Orders" VALUES(13,9,1,99.99,'2020-03-01')
        INSERT INTO "Orders" VALUES(14,NULL,2,5,NULL)
        INSERT INTO "Orders" VALUES(15,6,NULL,NULL,'2020-01-10')
        INSERT INTO "Orders" VALUES(16,1,3,0.05,'2021-01-10')
        """;

    /// <summary>Statements in the language of HSQLDB 1.8, each with the answer of LibreOffice behind the arrow; an exclamation mark for one it refuses.</summary>
    const string Plain = """
        SELECT "ID","Name" FROM "People" ORDER BY "Name" => 8|~ / 2|adler / 1|Adler / 4|Bar / 6|Ba r / 3|Bär / 7|Ba-r / 5|Zoë O'Hara
        SELECT "ID","Free" FROM "People" ORDER BY "Free","ID" => 4|~ / 8| / 3|blau / 5|Gelb / 6|grün / 7|Grün / 1|Rot / 2|ROT
        SELECT "ID" FROM "People" WHERE "Name" < 'Bar' => 1 / 2
        SELECT "ID" FROM "People" WHERE "Name" LIKE 'Ba_r' => 6 / 7
        SELECT "ID" FROM "People" WHERE "Free" = 'rot' => 1 / 2
        SELECT "ID" FROM "People" WHERE NOT "Town" = 'Ulm' => 2 / 5 / 6 / 7 / 8
        SELECT "ID" FROM "People" WHERE "Price" BETWEEN 0 AND 10.5 => 1 / 2 / 5 / 7
        SELECT "ID" FROM "People" WHERE "Day" > {d '2020-01-05'} OR "ID" = 1 => 1 / 2 / 5 / 8
        SELECT "ID" FROM "People" WHERE "Yes" = 1 => 1 / 4 / 6 / 7
        SELECT "ID", GREAT FROM "People" WHERE GREAT > 3 => 1|7 / 2|5 / 6|5 / 7|12
        SELECT "GREAT"/2, "GREAT"/2.0, "GREAT"+0.5, -"GREAT" FROM "People" WHERE "ID" < 4 => 3|3.5|7.5|-7 / 2|2.5|5.5|-5 / -1|-1.5|-2.5|3
        SELECT "Price"/3, "Price"*1.5, "Price"*"Size", 1/3, 1.0/3, 1.00/3, 10/4.0 FROM "People" WHERE "ID" = 1 => 3.5|15.75|13.125|0|0.3|0.33|2.5
        SELECT "Name" || "Price", "Name" || "Size", "Name" || "Day", "Name" || "Yes" FROM "People" WHERE "ID" = 1 => Adler10.5|Adler1.25|Adler2020-01-05|Adlertrue
        SELECT COUNT(*), COUNT("Price"), SUM("Price"), AVG("Price"), AVG("GREAT") FROM "People" => 8|7|1234684.81|176383.54|3
        SELECT "Town", COUNT(*) AS "N" FROM "People" GROUP BY "Town" HAVING COUNT(*) > 1 ORDER BY "N" DESC, "Town" => Essen|2 / Ulm|2
        SELECT "Town", COUNT(*) FROM "People" GROUP BY "Town" => Ulm|2 / Aalen|1 / ~|1 / Essen|2 / aalen|1 / Öhringen|1
        SELECT DISTINCT "Town" FROM "People" => ~ / aalen / Aalen / Essen / Öhringen / Ulm
        SELECT "K"."Name", "O"."Sum" FROM "People" "K", "Orders" "O" WHERE "K"."ID" = "O"."Who" ORDER BY "O"."ID" => Adler|10.5 / Adler|20.25 / adler|1.1 / Ba r|~ / Adler|0.05
        SELECT "K"."Name", "O"."Sum" FROM "People" "K" LEFT JOIN "Orders" "O" ON "K"."ID" = "O"."Who" AND "O"."Sum" > 15 ORDER BY "K"."ID" => Adler|20.25 / adler|~ / Bär|~ / Bar|~ / Zoë O'Hara|~ / Ba r|~ / Ba-r|~ / ~|~
        SELECT "People"."Name", "Orders"."Sum" FROM { oj "People" LEFT OUTER JOIN "Orders" ON "People"."ID" = "Orders"."Who" } WHERE "Orders"."ID" IS NULL ORDER BY "People"."ID" => Bär|~ / Bar|~ / Zoë O'Hara|~ / Ba-r|~ / ~|~
        SELECT "Name", (SELECT SUM("Sum") FROM "Orders" WHERE "Orders"."Who" = "People"."ID") AS "S" FROM "People" WHERE "ID" < 4 ORDER BY "ID" => Adler|30.80 / adler|1.1 / Bär|~
        SELECT "Name" FROM "People" WHERE "ID" NOT IN (SELECT "Who" FROM "Orders") ORDER BY "ID" => Bär / Bar / Zoë O'Hara / Ba-r / ~
        SELECT "Name" FROM "People" WHERE EXISTS (SELECT * FROM "Orders" WHERE "Who" = "People"."ID" AND "Sum" > 5) => Adler
        SELECT "X"."Name" FROM (SELECT "Name", "ID" FROM "People" WHERE "ID" < 3) AS "X" ORDER BY "X"."ID" => Adler / adler
        SELECT "Town" FROM "People" UNION SELECT "Name" FROM "People" WHERE "ID" < 3 => ~ / aalen / Aalen / adler / Adler / Essen / Öhringen / Ulm
        SELECT "Town" FROM "People" EXCEPT SELECT "Town" FROM "People" WHERE "ID" = 1 => ~ / aalen / Aalen / Essen / Öhringen
        SELECT CASE WHEN "Price" > 10 THEN 'much' WHEN "Price" IS NULL THEN 'none' ELSE 'little' END FROM "People" WHERE "ID" < 4 => much / little / none
        SELECT CAST("Price" AS INTEGER), CAST("Size" AS INTEGER) FROM "People" WHERE "ID" IN (1,2,4,6) => 10|1 / 7|0 / -3|-2 / 100|3
        SELECT "ID" FROM "People" WHERE "ID" > ALL (SELECT "Who" FROM "Orders" WHERE "Who" < 5) => 3 / 4 / 5 / 6 / 7 / 8
        SELECT EXTRACT(YEAR FROM "Day") AS "Y", SUM("Sum") FROM "Orders" GROUP BY EXTRACT(YEAR FROM "Day") ORDER BY 1 => ~|5 / 2020|131.84 / 2021|0.05
        SELECT LIMIT 1 2 "ID" FROM "People" ORDER BY "ID" => 2 / 3
        SELECT "ID" FROM "People" ORDER BY "ID" LIMIT 2 OFFSET 3 => 4 / 5
        SELECT DAYOFWEEK("Day"), DAYOFYEAR("Day"), WEEK("Day"), QUARTER("Day"), DAYNAME("Day"), MONTHNAME("Day") FROM "People" WHERE "ID" = 1 => 1|5|1|1|Sunday|January
        SELECT DATEDIFF('dd', "Day", {d '2020-03-01'}), DATEDIFF('mm', "Day", {d '2020-03-01'}), DATEDIFF('yy', "Day", {d '2020-03-01'}) FROM "People" WHERE "ID" = 3 => 61|3|1
        SELECT CONCAT("Name", "Town"), INSERT("Name", 2, 1, 'XX'), LOCATE('r', "Name"), SOUNDEX("Name"), DIFFERENCE("Name", 'Adler') FROM "People" WHERE "ID" IN (1,3) => AdlerUlm|AXXler|5|A346|0 / BärUlm|BXXr|3|B600|4
        SELECT IFNULL("Town", '-'), CASEWHEN("ID" > 3, 'g', 'k'), CONVERT("ID", VARCHAR(10)) FROM "People" WHERE "ID" = 4 => -|g|4
        SELECT TO_CHAR("Day", 'DD.MM.YYYY'), TO_CHAR("Seen", 'YYYY-MM-DD HH24:MI:SS') FROM "People" WHERE "ID" = 1 => 05.01.2020|2020-01-05 13:45:10
        SELECT 7/2, 7.0/2, 7/2.00, 1.5*1.25, -7/2, MOD(-7,3), ROUND(2.5,0), ROUND(-2.5,0) FROM "People" WHERE "ID" = 1 => 3|3.5|3.50|1.875|-3|-1|3|-2
        SELECT '5' + 1, '5' * '2', "ID" + "Name" FROM "People" WHERE "ID" = 1 => 51|10|1Adler
        SELECT "Size"/0 FROM "People" WHERE "ID" = 1 => Infinity
        SELECT "ID"/0 FROM "People" => !
        SELECT "id" FROM "People" WHERE => !
        """;

    /// <summary>Statements in the language of Firebird 3, where they are answered otherwise.</summary>
    const string Fire = """
        SELECT "ID","Name" FROM "People" ORDER BY "Name" => 8|~ / 1|Adler / 6|Ba r / 7|Ba-r / 4|Bar / 3|Bär / 5|Zoë O'Hara / 2|adler
        SELECT "ID" FROM "People" WHERE "Name" < 'Bar' => 1 / 6 / 7
        SELECT "Price"/3, "Price"*1.5, "Price"/"GREAT", "GREAT"/"Price" FROM "People" WHERE "ID" = 1 => 3.50|15.750|1.50|0.66
        SELECT "Name" || "Price", "Name" || "Size", "Name" || "Time", "Name" || "Yes" FROM "People" WHERE "ID" = 1 => Adler10.50|Adler1.250000000000000|Adler13:45:10.0000|AdlerTRUE
        SELECT "Town", COUNT(*) FROM "People" GROUP BY "Town" => ~|1 / Aalen|1 / Essen|2 / Ulm|2 / aalen|1 / Öhringen|1
        SELECT "Name" FROM "People" WHERE "ID" NOT IN (SELECT "Who" FROM "Orders") ORDER BY "ID" =>
        SELECT CAST("Price" AS INTEGER), CAST("Size" AS INTEGER) FROM "People" WHERE "ID" IN (1,2,4,6) => 11|1 / 7|0 / -3|-3 / 100|3
        SELECT TRIM(BOTH 'r' FROM "Name"), TRIM(LEADING 'B' FROM "Name"), REVERSE("Name") FROM "People" WHERE "ID" = 3 => Bä|är|räB
        SELECT FIRST 2 SKIP 1 "ID" FROM "People" ORDER BY "ID" => 2 / 3
        SELECT "ID" FROM "People" ORDER BY "ID" ROWS 2 TO 4 => 2 / 3 / 4
        SELECT "ID" FROM "People" ORDER BY "ID" OFFSET 2 ROWS FETCH NEXT 3 ROWS ONLY => 3 / 4 / 5
        SELECT DATEADD(1 MONTH TO "Day"), DATEADD(DAY, 10, "Day"), DATEADD(-1 YEAR TO "Day") FROM "People" WHERE "ID" = 2 => 2020-03-29|2020-03-10|2019-02-28
        SELECT EXTRACT(WEEKDAY FROM "Day"), EXTRACT(YEARDAY FROM "Day"), EXTRACT(WEEK FROM "Day") FROM "People" WHERE "ID" = 1 => 0|4|1
        SELECT IIF("ID" > 3, 'g', 'k'), LPAD("Name", 8, '*'), OVERLAY("Name" PLACING 'XX' FROM 2 FOR 1) FROM "People" WHERE "ID" = 1 => k|***Adler|AXXler
        SELECT TRUNC("Price", 1), ROUND(2.5), ROUND(-2.5), ROUND(1234.567, -2), MAXVALUE(1, 5, 3) FROM "People" WHERE "ID" = 1 => 10.50|3|-3|1200.000|5
        SELECT "ID" FROM "People" WHERE "Name" STARTING WITH 'Ba' => 4 / 6 / 7
        SELECT "ID" FROM "People" WHERE "Name" CONTAINING 'AD' => 1 / 2
        SELECT "ID" FROM "People" WHERE "Yes" IS NOT TRUE => 2 / 3 / 5 / 8
        SELECT "ID" FROM "People" WHERE "Name" IS DISTINCT FROM 'Adler' => 2 / 3 / 4 / 5 / 6 / 7 / 8
        SELECT COUNT(*) FROM "People" CROSS JOIN "Orders" => 56
        SELECT "Short" || '.', CHAR_LENGTH("Short") FROM "People" WHERE "ID" = 1 => ab   .|5
        WITH "X" AS (SELECT "ID" FROM "People" WHERE "ID" < 3) SELECT * FROM "X" => 1 / 2
        SELECT 'a', CURRENT_DATE - CURRENT_DATE FROM RDB$DATABASE => a|0
        """;

    /// <summary>A line of the lists above: the statement and the answer.</summary>
    static (string Statement, string Answer) Parted(string line) => line.LastIndexOf(" =>", StringComparison.Ordinal) is var at && at + 4 < line.Length ? (line[..at], line[(at + 4)..].TrimEnd('\r')) : (line[..at], "");

    void Statements()
    {
        var data = Workbook.Open(Hsql(Asked)).Database!;
        string Answer(Func<DatabaseRows> asked)
        {
            try
            {
                return Said(asked());
            }
            catch (FormatException)
            {
                return "!";
            }
        }
        foreach (var line in Plain.Split('\n', StringSplitOptions.RemoveEmptyEntries))
        {
            var (statement, answer) = Parted(line);
            Is(statement, answer, Answer(() => data.Read(statement)));
        }
        // The same rows in a database of the other kind: its decimal numbers have all their places.
        DatabaseRows? Tables(string name, bool quoted)
        {
            if (data.Tables.All(t => t.Name != name))
                return null;
            var rows = data.Read(name);
            return new([.. rows.Columns.Select(c => new DatabaseColumn(c.Name, c.Type, c.Digits, c.Length) { Kind = c.Kind == "CHAR" ? "CHAR" : "VARCHAR" })],
                [.. rows.Rows.Select(r => r.Select((v, i) => v is decimal number ? OdfStatement.Scaled(number, rows.Columns[i].Digits) : v).ToArray())]);
        }
        foreach (var line in Fire.Split('\n', StringSplitOptions.RemoveEmptyEntries))
        {
            var (statement, answer) = Parted(line);
            Is("Firebird: " + statement, answer, Answer(() => OdfStatement.Ask(statement, new OdfAsking(Tables, OdfDialect.Firebird, _ => null, Culture.Get("en-US")))));
        }
        Is("names of columns that are worked out", "A|| COUNT(*)| SUM(\"Orders\".\"Sum\")", string.Join("|", data.Read("SELECT \"Who\" AS \"A\", 1 + 1, COUNT(*), SUM(\"Sum\") FROM \"Orders\" GROUP BY \"Who\"").Columns.Select(c => c.Name)));
        // A statement that puts everything together with everything ends some day, and says so.
        Refused<FormatException>("a statement without an end", () => data.Read("SELECT COUNT(*) FROM " + string.Join(", ", Enumerable.Range(0, 12).Select(i => $"\"People\" \"P{i}\""))));
        Refused<FormatException>("a statement deep within itself", () => data.Read("SELECT " + new string('(', 100_000) + "1" + new string(')', 100_000) + " FROM \"People\""));
        Long(data);
    }

    /// <summary>Statements of thousands of parts, as programs write them, and such as only somebody writes who means harm: each is answered or refused, none ends the program.</summary>
    void Long(Database data)
    {
        static string Many(int count, string between, Func<int, string> part) => string.Join(between, Enumerable.Range(1, count).Select(part));
        static string Nested(int count, string before, string within, string after) => string.Concat(Enumerable.Repeat(before, count)) + within + string.Concat(Enumerable.Repeat(after, count));
        string One(string statement)
        {
            try
            {
                return $"{data.Read(statement).Rows[0][0]}";
            }
            catch (FormatException)
            {
                return "!";
            }
        }
        Is("many conditions of which one holds", "8", One("SELECT COUNT(*) FROM \"People\" WHERE " + Many(20_000, " OR ", i => $"\"ID\" = {i}")));
        Is("many conditions that all hold", "7", One("SELECT COUNT(*) FROM \"People\" WHERE " + Many(20_000, " AND ", i => $"\"ID\" <> {(i == 77 ? 3 : i + 10)}")));
        Is("conditions of both kinds in their order", "2", One("SELECT COUNT(*) FROM \"People\" WHERE " + Many(3_000, " OR ", i => $"\"ID\" = {i} AND \"Town\" = 'Ulm' AND \"ID\" < 100")));
        Is("many tables joined by the same", "6", One("SELECT COUNT(*) FROM \"Orders\" \"O0\"" + string.Concat(Enumerable.Range(1, 40).Select(i => $" LEFT JOIN \"People\" \"P{i}\" ON \"O0\".\"Who\" = \"P{i}\".\"ID\"")) + " WHERE \"O0\".\"Who\" IS NOT NULL"));
        Is("many statements put together", "2000", One("SELECT COUNT(*) FROM (" + Many(2_000, " UNION ALL ", i => $"SELECT {i} AS \"N\" FROM \"People\" WHERE \"ID\" = 1") + ") \"X\""));
        Is("each once, and one taken away in the end", "4", One("SELECT COUNT(*) FROM (" + Many(500, " UNION ", i => $"SELECT {i % 5} AS \"N\" FROM \"People\"") + " EXCEPT SELECT 3 FROM \"People\") \"X\""));
        // In brackets a statement or joins may stand; which it is shows only far behind where brackets lie within brackets.
        Is("a statement in many brackets", "8", One("SELECT COUNT(*) FROM " + Nested(20, "(", "SELECT * FROM \"People\"", ")") + " \"X\""));
        Is("joins in many brackets", "5", One("SELECT COUNT(*) FROM " + Nested(20, "(", "\"Orders\" INNER JOIN \"People\" ON \"Orders\".\"Who\" = \"People\".\"ID\" OR 1 = 0", ")") + " WHERE \"Orders\".\"ID\" <> 13"));
        Is("a statement in brackets put together with another", "16", One("SELECT COUNT(*) FROM ((SELECT \"ID\" FROM \"People\") UNION ALL (SELECT \"ID\" FROM \"People\")) \"X\""));
        Is("a statement in brackets joined with a table", "8", One("SELECT COUNT(*) FROM ((SELECT \"ID\" FROM \"People\") \"A\" INNER JOIN \"People\" \"B\" ON \"A\".\"ID\" = \"B\".\"ID\")"));
        Is("statements within statements", "8", One(Nested(20, "SELECT * FROM (", "SELECT COUNT(*) FROM \"People\"", ") \"X\"")));
        foreach (var (what, statement) in new[]
        {
            ("nonsense in brackets", "SELECT * FROM " + Nested(60, "((", "SELECT nonsense", "))")), ("brackets that are not closed", "SELECT * FROM " + new string('(', 50_000)),
            ("a sum of very many parts", "SELECT " + Many(60_000, " + ", _ => "1") + " FROM \"People\""), ("a text of very many parts", "SELECT " + Many(60_000, " || ", _ => "'a'") + " FROM \"People\""),
            ("statements within statements without end", Nested(5_000, "SELECT * FROM (", "SELECT 1 FROM \"People\"", ") \"X\"")),
            ("cases within cases", "SELECT " + Nested(50_000, "CASE WHEN 1 = 1 THEN ", "1", " END") + " FROM \"People\""),
        })
            Is(what, "!", One(statement));
        // The formulas of reports.
        object? Worked(string formula) => OdfReportFormula.Parse("rpt:" + formula)?.Value(new OdfReportState { Field = _ => 1m, Culture = Culture.Get("en-US") });
        Is("a report's sum of many parts", "1500", $"{Worked(Many(1_500, "+", _ => "[A]"))}");
        foreach (var (what, formula) in new[] { ("very many parts", Many(60_000, "+", _ => "1")), ("brackets", Nested(60_000, "(", "1", ")")), ("signs", Nested(60_000, "-", "1", "")), ("percent signs", Nested(60_000, "", "1", "%")), ("functions", Nested(60_000, "ABS(", "1", ")")) })
            Is("a report's formula of " + what, "", $"{Worked(formula)}");
    }

    // ---------------------------------------------------------------- how tables are shown

    const string LookStyles = """
        <style:style style:name="co1" style:family="table-column" style:data-style-name="N1"><style:table-column-properties style:column-width="5cm"/></style:style>
        <style:style style:name="co2" style:family="table-column"><style:table-column-properties style:column-width="2.5cm"/></style:style>
        <style:style style:name="ce1" style:family="table-cell"><style:paragraph-properties fo:text-align="end"/></style:style>
        <number:date-style style:name="N1"><number:day number:style="long"/><number:text>.</number:text><number:month number:style="long"/><number:text>.</number:text><number:year number:style="long"/></number:date-style>
        """;

    /// <summary>Widths, formats, hidden columns, the order of the rows and filters of a table as LibreOffice writes them.</summary>
    void Looks()
    {
        static string Look(string order, string filter, bool applied) => "<db:table-representations><db:table-representation db:name=\"Orders\"" + (applied ? " db:apply-filter=\"true\"" : "") + "><db:columns><db:column db:name=\"Day\" db:style-name=\"co1\"/><db:column db:name=\"Sum\" db:style-name=\"co2\" db:default-cell-style-name=\"ce1\"/>"
            + $"<db:column db:name=\"Who\" db:visible=\"false\"/></db:columns><db:filter-statement db:command=\"{Xml(filter)}\"/><db:order-statement db:command=\"{Xml(order)}\"/></db:table-representation></db:table-representations>";
        static string Kept(Worksheet sheet) => string.Join(",", Enumerable.Range(1, sheet.UsedRange!.Value.LastRow).Where(r => !sheet.IsRowHidden(r)).Select(r => sheet.Text(r, 0)));
        var sheet = Workbook.Open(Hsql(Asked, Look("\"Orders\".\"Day\" DESC, \"ID\"", "\"Count\" >= 3 AND \"Sum\" < 20", true), LookStyles)).Sheets[1];
        Is("the order of the rows", "16,13,11,12,10,15,14", string.Join(",", Enumerable.Range(1, 7).Select(r => sheet.Text(r, 0))));
        Is("widths of columns", ("5.0", "2.5"), (sheet.ColumnCentimeters(4).ToString("0.0", CultureInfo.InvariantCulture), sheet.ColumnCentimeters(3).ToString("0.0", CultureInfo.InvariantCulture)));
        Is("a format", "10.01.2021", sheet.Text(1, 4));
        Is("a hidden column", (true, false), (sheet.IsColumnHidden(1), sheet.IsColumnHidden(2)));
        Is("aligned to the right", HorizontalAlignment.Right, sheet.Style(1, 3).Alignment.Horizontal);
        Is("a filter", "16,12,10", Kept(sheet));
        Is("one of several values", "11,14", Kept(Workbook.Open(Hsql(Asked, Look("\"ID\"", "\"ID\" = 11 OR \"ID\" = 14 OR \"ID\" = 99", true))).Sheets[1]));
        Is("one that is not applied", "10,11,12,13,14,15,16", Kept(Workbook.Open(Hsql(Asked, Look("\"ID\"", "\"ID\" = 11", false))).Sheets[1]));
        Is("one no filter of a sheet says", "10,11,12,13,14,15,16", Kept(Workbook.Open(Hsql(Asked, Look("\"ID\"", "\"ID\" = 11 OR \"Sum\" = 5", true))).Sheets[1]));
        Is("an order that is none", "10,11,12,13,14,15,16", Kept(Workbook.Open(Hsql(Asked, Look("(((", "", false))).Sheets[1]));
    }

    // ---------------------------------------------------------------- bytes

    static readonly byte[] Picture = Convert.FromHexString("89504E470D0A1A0A0000000D4948445200000001000000010802000000907753DE0000000C49444154789C63F8CFC0000003010100C9FE92EF0000000049454E44AE426082");

    /// <summary>Pictures and other bytes in a table.</summary>
    void Picturing()
    {
        var script = "CREATE MEMORY TABLE \"Things\"(\"ID\" INTEGER NOT NULL PRIMARY KEY,\"Look\" LONGVARBINARY,\"Note\" VARBINARY(20))\nSET SCHEMA PUBLIC\n"
            + $"INSERT INTO \"Things\" VALUES(1,'{Convert.ToHexString(Picture)}','00ff10')\nINSERT INTO \"Things\" VALUES(2,NULL,'01')\n";
        var book = Workbook.Open(Hsql(script));
        var sheet = book.Sheets[0];
        Is("a picture in its cell", Convert.ToHexString(Picture), Convert.ToHexString(sheet[1, 1].Rich?.Picture?.Data ?? []));
        Is("other bytes as a line", true, sheet.Text(1, 2).StartsWith("3 bytes ", StringComparison.Ordinal));
        Is("both asked for", $"1|{Convert.ToHexString(Picture)}|00FF10 / 2|~|01", Said(book.Database!.Read("Things")));
        sheet.DeleteRows(1, 1);
        sheet.Enter("C3", "cafe");
        sheet.Enter("A3", "3");
        Is("rows that moved keep theirs, digits are bytes", "2|~|01 / 3|~|CAFE", Said(book.Database!.Read("Things")));
    }

    // ---------------------------------------------------------------- databases elsewhere

    /// <summary>A file that names a database elsewhere: what it says itself can be seen.</summary>
    void Elsewhere()
    {
        const string Content = """
            <db:data-source><db:connection-data><db:database-description><db:server-database db:type="sdbc:mysql:jdbc" db:hostname="data.example.com" db:port="3306" db:database-name="shop"/></db:database-description></db:connection-data></db:data-source>
            <db:queries><db:query db:name="All" db:command="SELECT * FROM &quot;Goods&quot;"/></db:queries>
            <db:schema-definition><db:table-definitions><db:table-definition db:name="Goods"><db:column-definitions><db:column-definition db:name="No" db:type-name="INTEGER" db:is-nullable="no-nulls"/><db:column-definition db:name="Name" db:type-name="VARCHAR" db:precision="40"/></db:column-definitions>
            <db:keys><db:key db:type="primary"><db:key-columns><db:key-column db:name="No"/></db:key-columns></db:key></db:keys></db:table-definition></db:table-definitions></db:schema-definition>
            <db:table-representations><db:table-representation db:name="shop.Goods"/><db:table-representation db:name="shop.Buyers"><db:columns><db:column db:name="Mail"/></db:columns></db:table-representation></db:table-representations>
            """;
        var data = Workbook.Open(Base(Content)).Database!;
        Is("a database elsewhere", ("sdbc:mysql:jdbc://data.example.com:3306/shop", false), (data.Address, data.IsEmbedded));
        Is("the tables it tells of", "Goods(No Whole key,Name Text) Buyers(Mail Text)", string.Join(" ", data.Tables.Select(t => $"{t.Name}({string.Join(",", t.Columns.Select(c => $"{c.Name} {c.Type}{(c.IsKey ? " key" : "")}"))})")));
        Is("their headings", "No|Name", Shown(data.Tables[0].Sheet!));
        Is("a query of it has no rows", "No,Name:0", data.Read("All") is var rows ? string.Join(",", rows.Columns.Select(c => c.Name)) + ":" + rows.Rows.Count : "");
        Is("one that tells of no table", (1, "sdbc:dbase:file:///opt/data"), Workbook.Open(Base("<db:data-source><db:connection-data><db:connection-resource xlink:href=\"sdbc:dbase:file:///opt/data\"/></db:connection-data></db:data-source>")) is var empty ? (empty.Sheets.Count, empty.Database!.Address) : default);
    }

    // ---------------------------------------------------------------- Firebird

    /// <summary>A backup of Firebird, record by record: a kind, and numbers with their values up to a zero.</summary>
    sealed class FireFile
    {
        readonly List<byte> file = [];

        public byte[] Bytes => [.. file];

        /// <summary>A long value: its attribute only says how many bytes follow.</summary>
        public sealed record Counted(byte[] Bytes);

        static byte[] Small(int value) => [(byte)value, (byte)(value >> 8), (byte)(value >> 16), (byte)(value >> 24)];

        public FireFile Add(int kind, params (int Number, object Value)[] said)
        {
            file.Add((byte)kind);
            foreach (var (number, value) in said)
            {
                var bytes = value switch { int whole => Small(whole), long great => BitConverter.GetBytes(great), Counted counted => Small(counted.Bytes.Length), string text => Encoding.UTF8.GetBytes(text), _ => (byte[])value };
                file.AddRange([(byte)number, (byte)bytes.Length, .. bytes]);
                if (value is Counted { Bytes: var long_ })
                    file.AddRange(long_);
            }
            file.Add(0);
            return this;
        }

        public FireFile End(int kind = 9)
        {
            file.Add((byte)kind);
            return this;
        }

        public FireFile Column(string name, int type, int length, int place, params (int Number, object Value)[] more) => Add(4, [(1, name), (13, place), (8, type), (10, length), (22, place), .. more]);

        /// <summary>A row, packed: runs of zeros by their number, the rest as it stands.</summary>
        public FireFile Row(params byte[][] values)
        {
            byte[] all = [.. values.SelectMany(v => v)];
            Add(6, (1, all.Length + 4), (17, all.Length));
            file[^1] = 2;
            for (var i = 0; i < all.Length;)
            {
                var zeros = 0;
                while (i + zeros < all.Length && all[i + zeros] == 0 && zeros < 100)
                    zeros++;
                if (zeros > 1)
                {
                    file.AddRange([(byte)(256 - zeros), 0]);
                    i += zeros;
                }
                else
                    file.AddRange([1, all[i++]]);
            }
            return this;
        }

        /// <summary>A long value of the row before, in pieces of a size.</summary>
        public FireFile Long(int column, byte[] value, int piece)
        {
            var pieces = value.Chunk(piece).ToList();
            Add(7, (3, column), (6, piece), (5, pieces.Count), (4, 0));
            file[^1] = 7;
            foreach (var part in pieces)
                file.AddRange([(byte)part.Length, (byte)(part.Length >> 8), .. part]);
            return this;
        }
    }

    static byte[] Large(int value) => [(byte)(value >> 24), (byte)(value >> 16), (byte)(value >> 8), (byte)value];

    static byte[] Filled(params byte[] bytes) => [.. bytes, .. new byte[(4 - bytes.Length % 4) % 4]];

    static byte[] Varying(string text) => [.. Large(Encoding.UTF8.GetByteCount(text)), .. Filled(Encoding.UTF8.GetBytes(text))];

    const string EmbeddedFire = "<db:data-source><db:connection-data><db:connection-resource xlink:href=\"sdbc:embedded:firebird\" xlink:type=\"simple\"/></db:connection-data></db:data-source>";

    /// <summary>A backup with a table of all kinds of columns, one that names it, and a view.</summary>
    static byte[] Things()
    {
        var said = (string text) => new FireFile.Counted(Encoding.UTF8.GetBytes(text + "\0"));
        var none = Large(-1);
        var there = Large(0);
        var file = new FireFile().Add(0, (2, 10), (4, 1), (5, 1)).Add(1, (10, said("a remark on the whole")));
        file.Add(2, (1, "D1"), (8, 8), (10, 4)).Add(2, (1, "D2"), (8, 37), (37, said("COMPUTED BY (\"PRICE\" * 2)")));
        file.Add(3, (1, "THINGS"), (18, 0), (13, said("what there is")));
        file.Column("PRICE", 16, 8, 1, (9, 2), (11, -2)).Column("ID", 8, 4, 0, (2, "D1"), (38, 1), (46, "GEN"), (47, 1));
        file.Column("TWICE", 16, 8, 2, (2, "D2"), (9, 2), (11, -2), (23, 1)).Column("NAME", 37, 80, 3, (42, 4), (39, said("DEFAULT 'new'")), (35, said("what it is called"))).Column("CODE", 14, 3, 4, (42, 1));
        file.Column("DAY", 12, 4, 5).Column("AT", 35, 8, 6).Column("GOOD", 23, 1, 7).Column("LOOK", 261, 8, 8, (9, 0)).Column("NOTE", 261, 8, 9, (9, 1)).Column("SIZE", 27, 8, 10).Column("KIND", 14, 16, 11, (42, 4)).End();
        file.Add(3, (1, "PARTS"), (18, 0)).Column("OF", 8, 4, 0).Column("COUNT", 7, 2, 1).End();
        file.Add(3, (1, "CHEAP"), (18, 1), (2, new FireFile.Counted([5, 2, 77, 0, 9])), (14, said("SELECT \"NAME\" FROM \"THINGS\" WHERE \"PRICE\" < 10"))).Column("NAME", 37, 80, 0, (42, 4), (3, "NAME"), (4, 0)).End();
        file.Add(26, (1, "GEN"), (3, 7L), (8, 1), (9, 1)).Add(26, (1, "FREE"), (3, 40L));
        file.Add(8, (1, "THINGS")).Add(5, (1, "KEY1"), (2, 1), (4, 1), (5, "ID"));
        // Values of eight bytes, a text in three, bytes, a day, a moment, a logical value, where long values are, a number, a text of a fixed length; then for each whether it is there.
        file.Row([[0, 0, 0, 0, .. Large(1995)], Large(5), Varying("chäir"), Filled(1, 0, 255), Large(57000), [.. Large(57000), .. Large(36_005_000)], Filled(1), [0, 0, 0, 128, 0, 0, 0, 1], [0, 0, 0, 128, 0, 0, 0, 2], [0x3F, 0xF4, 0, 0, 0, 0, 0, 0], Encoding.ASCII.GetBytes("ab" + new string(' ', 14)), .. Enumerable.Repeat(there, 11)]);
        file.Long(8, Picture, 30).Long(9, Encoding.UTF8.GetBytes(new string('x', 70_000) + "ß"), 60_000);
        file.Row([[255, 255, 255, 255, .. Large(-150)], Large(6), Varying(""), new byte[4], new byte[4], new byte[8], new byte[4], new byte[8], new byte[8], new byte[8], new byte[16], there, there, .. Enumerable.Repeat(none, 9)]).End();
        file.Add(8, (1, "PARTS")).Add(5, (1, "WHO"), (2, 1), (5, "OF"), (8, "KEY1")).Row(Large(5), Large(4), there, there).End();
        file.Add(13, (1, "T"), (2, new FireFile.Counted([1, 9, 0])), (3, said("AS BEGIN END"))).Add(31, (1, "PK"), (2, "PRIMARY KEY"), (3, "THINGS"), (6, "KEY1")).Add(31, (1, "FK"), (2, "FOREIGN KEY"), (3, "PARTS"), (6, "WHO"));
        file.Add(32, (1, "FK"), (2, "PK"), (4, "CASCADE"), (5, "SET NULL")).End(10);
        return file.Bytes;
    }

    void Backup()
    {
        var file = Things();
        var book = Workbook.Open(Base(EmbeddedFire, "", ("database/firebird.fbk", file)));
        var data = book.Database!;
        Is("a backup of Firebird", ("sdbc:embedded:firebird", true, "THINGS,PARTS,CHEAP"), (data.Address, data.IsEmbedded, string.Join(",", data.Tables.Select(t => t.Name))));
        Is("its columns", "ID Whole key must counts, PRICE Decimal, TWICE Decimal ((\"PRICE\" * 2)), NAME Text (what it is called) ='new', CODE Bytes, DAY Date, AT Moment, GOOD Logical, LOOK Bytes, NOTE Text, SIZE Real, KIND Text",
            string.Join(", ", data.Tables[0].Columns.Select(c => $"{c.Name} {c.Type}{(c.IsKey ? " key" : "")}{(c.IsRequired ? " must" : "")}{(c.IsCounted ? " counts" : "")}{(c.Formula != null ? $" ({c.Formula})" : "")}{(c.Description != null ? $" ({c.Description})" : "")}{(c.Default != null ? " =" + c.Default : "")}")));
        Is("a remark and a relation", ("what there is", "OF -> THINGS(ID) Cascade SetNull"), (data.Tables[0].Description, string.Join("; ", data.Tables[1].Relations.Select(r => $"{r.Columns[0]} -> {r.Table}({r.TableColumns[0]}) {r.OnUpdate} {r.OnDelete}"))));
        var rows = data.Read("THINGS").Rows;
        Is("the rows", "5|19.95|39.90|chäir|0100FF|2014-12-09|2014-12-09 01:00:00.5|true|1.25|ab / 6|-1.50|-3.00|~|~|~|~|~|~|~", string.Join(" / ", rows.Select(r => string.Join("|", r.Where((_, i) => i is not (8 or 9)).Select(Said)))));
        Is("long values", (Convert.ToHexString(Picture), 70_001, 'ß', null), (Convert.ToHexString((byte[]?)rows[0][8] ?? []), ((string?)rows[0][9])?.Length, ((string?)rows[0][9])?[^1], rows[1][8]));
        Is("a view of it", "~", Said(data.Read("CHEAP")));
        book.Sheets[0].Enter("B2", "5");
        Is("a column that is worked out follows the others", "10.00", Said(data.Read("SELECT \"TWICE\" FROM \"THINGS\" WHERE \"ID\" = 5")));
        // One cut short gives what can be read of it, or is refused; nothing else happens.
        for (var length = 0; length < file.Length; length += length < 1600 ? 13 : 6000)
        {
            try
            {
                Workbook.Open(Base(EmbeddedFire, "", ("database/firebird.fbk", file[..length])));
            }
            catch (InvalidDataException)
            {
            }
        }
        Is("cut short everywhere", true, true);
        Refused<InvalidDataException>("something else in its place", () => Workbook.Open(Base(EmbeddedFire, "", ("database/firebird.fbk", "this is no backup"u8.ToArray()))));
    }

    // ---------------------------------------------------------------- damaged files

    /// <summary>Files with broken content end in the exception of all damaged files, or open with what there is.</summary>
    void Damaged()
    {
        Refused<InvalidDataException>("content that is no markup", () =>
        {
            var writer = new OdfPackageWriter("application/vnd.oasis.opendocument.base");
            writer.Add("content.xml", "text/xml", "<office:document-content"u8.ToArray());
            Workbook.OpenOdb(writer.ToArray());
        });
        Is("a view that asks itself", "!", Workbook.Open(Hsql("CREATE VIEW \"V\" (\"A\") AS SELECT * FROM \"V\"\n")).Database is { } data ? Tried(() => Said(data.Read("V"))) : "");
        var folders = string.Concat(Enumerable.Repeat("<db:query-collection db:name=\"a\">", 300)) + "<db:query db:name=\"q\" db:command=\"SELECT 1\"/>" + string.Concat(Enumerable.Repeat("</db:query-collection>", 300));
        Is("folders without an end", 0, Workbook.Open(Hsql(Asked, "<db:queries>" + folders + "</db:queries>")).Database!.Queries.Count);
        // A script whose lines are cut anywhere still opens, or is refused as damaged.
        for (var length = 0; length < Asked.Length; length += 97)
        {
            try
            {
                Workbook.Open(Hsql(Asked[..length]));
            }
            catch (InvalidDataException)
            {
            }
        }
        Is("a script cut anywhere", true, true);
    }

    static string Tried(Func<string> asked)
    {
        try
        {
            return asked();
        }
        catch (FormatException)
        {
            return "!";
        }
    }
}
