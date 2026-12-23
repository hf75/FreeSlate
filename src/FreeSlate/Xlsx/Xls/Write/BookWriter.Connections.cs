using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

// The connections of a workbook to data elsewhere. The globals have a record for each since Excel 2007 ([MS-XLS] 2.4.84
// DConn); before that a connection was a thing of the range or the pivot table that shows what it fetched, and there it
// stands still (2.4.80 DbQuery and what Excel 2000 added to it, 2.4.81 DBQueryExt).
sealed partial class BookWriter
{
    /// <summary>The pieces a command or an address is cut into (as Excel cuts them), those of a connection string, and those of the texts of a connection.</summary>
    const int CommandPiece = 115, ConnectionPiece = 255, SegmentPiece = 512;

    /// <summary>The longest list of the tables of a page.</summary>
    const int MostWebTables = 255;

    List<XElement>? connections;

    /// <summary>The connections of the workbook; those of its data model, which the format has not, Excel leaves out (measured).</summary>
    List<XElement> Connections => connections ??= [.. Children(Related(book.Part, "connections") is { } part ? Root(part) : null, "connection")
        .Where(c => Whole(c, "type") is >= 1 and <= 7 && Extension(c, "{DE250136-89BD-433C-8126-D09CA5730AF9}")?.Elements().Any(e => Flag(e, "model")) != true)];

    /// <summary>What has its data by which connection: a range or an XML map by its name, a pivot table's data by the number of its stream.</summary>
    readonly List<(XElement Connection, string? Name, int Stream)> uses = [];

    /// <summary>The connection something has its data by, by its number; the first to ask for one is noted as what uses it, since a connection names one.</summary>
    XElement? Connection(int? number, string? name, int stream = 0)
    {
        if (number == null || Connections.Find(c => Whole(c, "id") == number) is not { } connection)
            return null;
        if (!uses.Exists(u => u.Connection == connection))
            uses.Add((connection, name, stream));
        return connection;
    }

    /// <summary>The connections, those in use first (as Excel has them); of the others not those the user has deleted (measured).</summary>
    void ConnectionRecords()
    {
        foreach (var map in Children(XmlMaps, "Map"))
            Connection(Whole(Child(map, "DataBinding"), "ConnectionID"), Words(map, "Name"));
        foreach (var (connection, name, stream) in uses)
            ConnectionRecord(connection, name, stream);
        foreach (var connection in Connections)
        {
            if (!uses.Exists(u => u.Connection == connection) && !Flag(connection, "deleted"))
                ConnectionRecord(connection, null, 0);
        }
    }

    /// <summary>
    /// One connection. Of one that is in use its connection string, its command and its parameters stand with what uses it,
    /// not here (measured).
    /// </summary>
    void ConnectionRecord(XElement connection, string? name, int stream)
    {
        var used = name != null || stream > 0;
        var kind = Whole(connection, "type", 1, 7) ?? 5;
        var (data, web) = (Child(connection, "dbPr"), Child(connection, "webPr"));
        List<XElement> parameters = used ? [] : [.. Children(Child(connection, "parameters"), "parameter")];
        var tables = WebTables(web);
        output.Begin(Rt.DConn, Rt.ContinueFrt).U16(Rt.DConn).U16(0).U16(kind);
        output.U16(SheetRecords.Marks(connection, ("savePassword", 1, false), ("deleted", 8, false), ("onlyUseConnectionFile", 0x20, false), ("background", 0x40, false), ("refreshOnLoad", 0x80, false),
            ("saveData", 0x100, false)) | (Flag(web, "htmlTables") ? 2 : 0) | (tables != null ? 4 : 0) | (used ? 0 : 0x10));
        output.U16(parameters.Count).U16(0).U16(ConnectionMarks(connection)).U16(CommandMarks(connection));
        var refreshed = Whole(connection, "refreshedVersion", 0, 255) ?? 0;
        output.U8(refreshed).U8(refreshed).U8(Whole(connection, "minRefreshableVersion", 0, 255) ?? 0).U16(Whole(connection, "interval", 0, 0x7FFF) ?? 0);
        output.U16(web == null ? 3 : PageFormat(web)).I32((Whole(connection, "reconnectionMethod", 1, 3) ?? 1) - 1);
        output.U8(Text(connection, "credentials") switch { "none" => 1, "stored" => 2, "prompt" => 3, _ => 0 }).U8(0);
        Segments(Words(connection, "sourceFile"));
        Segments(Words(connection, "odcFile"));
        Segments(Words(connection, "name"));
        Segments(Words(connection, "description"));
        Segments(Words(connection, "singleSignOnId"));
        if (tables != null)
            Segments(tables);
        foreach (var parameter in parameters)
            ConnectionParameter(parameter);
        switch (kind)
        {
            case 1:
                Segments(used ? "" : Words(data, "connection"));
                break;
            case 4:
                Sequence(Words(web, "url"));
                Sequence(Words(web, "post"));
                break;
            case 5:
                // How many rows a cube shows of what is behind a value, then up to four connection strings by their kinds: the
                // first (0) is the connection's own, the third (2) that to a cube in a file.
                var olap = Child(connection, "olapPr");
                List<(int Kind, string Text)> strings = used ? [] : [(0, Words(data, "connection"))];
                if (!used && Words(olap, "localConnection") is { Length: > 0 } local)
                    strings.Add((2, local));
                output.I32(Whole(olap, "rowDrillCount") ?? 0).U16(strings.Count);
                foreach (var (what, _) in strings)
                    output.U16(what);
                output.Zeros(2 * (4 - strings.Count) + 2);
                foreach (var (_, text) in strings)
                    Segments(text);
                break;
            case 6:
                TextQuery(output, Child(connection, "textPr"));
                break;
        }
        Sequence(used ? "" : Words(data, "command"));
        Sequence(used ? "" : Words(data, "serverCommand"));
        Sequence(Words(web, "editPage"));
        output.U8(name != null ? 1 : stream > 0 ? 2 : 0);
        if (name != null)
            Segments(name);
        else if (stream > 0)
            output.U16(stream);
        output.End();
    }

    static string Words(XElement? element, string name) => XString.Decode(Text(element, name) ?? "");

    /// <summary>A text of a connection: its length, then the text in pieces ([MS-XLS] 2.5.297).</summary>
    void Segments(string text)
    {
        output.I32(text.Length);
        foreach (var piece in Pieces(text, SegmentPiece))
            output.Text(piece);
    }

    /// <summary>A command or an address, in more texts than one where it is long.</summary>
    void Sequence(string text)
    {
        var pieces = Pieces(text, CommandPiece);
        output.U16(pieces.Count);
        foreach (var piece in pieces)
            Segments(piece);
    }

    static List<string> Pieces(string text, int most)
    {
        var pieces = new List<string>();
        for (var at = 0; at < text.Length; at += most)
            pieces.Add(text.Substring(at, Math.Min(most, text.Length - at)));
        return pieces;
    }

    /// <summary>What both forms of a connection say of it: that it stays open, has not been asked yet, and takes its data from XML.</summary>
    static int ConnectionMarks(XElement? connection)
    {
        var web = Child(connection, "webPr");
        return SheetRecords.Marks(connection, ("keepAlive", 1, false), ("new", 2, false)) | SheetRecords.Marks(web, ("sourceData", 4, false), ("xml", 0x80, false));
    }

    /// <summary>What is particular to the kind of the connection: how a page is read, what the command of a database is ([MS-XLS] 2.5.57).</summary>
    static int CommandMarks(XElement? connection)
    {
        if (Child(connection, "webPr") is { } web)
            return SheetRecords.Marks(web, ("parsePre", 1, false), ("consecutive", 2, false), ("firstRow", 4, false), ("xl97", 8, false), ("textDates", 0x10, false), ("xl2000", 0x20, false));
        if (Whole(connection, "type") != 5)
            return 0;
        var olap = Child(connection, "olapPr");
        return (Whole(Child(connection, "dbPr"), "commandType", 0, 5) ?? 2) | (olap == null ? 0 : (Flag(olap, "localRefresh", true) ? 0 : 0x10)
            | SheetRecords.Marks(olap, ("local", 8, false), ("sendLocale", 0x20, false), ("serverNumberFormat", 0x40, true), ("serverFill", 0x80, true), ("serverFontColor", 0x100, true), ("serverFont", 0x200, true)));
    }

    /// <summary>How much of a page's look comes along: nothing, that of the text, all.</summary>
    static int PageFormat(XElement? web) => Text(web, "htmlFormat") switch { "all" => 3, "rtf" => 2, _ => 1 };

    /// <summary>The tables of a page that are wanted, by their numbers and, in quotation marks, their names; null for the whole page.</summary>
    static string? WebTables(XElement? web) => Child(web, "tables") is not { } tables ? null
        : SheetRecords.Cut(string.Join(',', tables.Elements().Select(t => t.Name.LocalName switch { "x" => Text(t, "v"), "s" => $"\"{Words(t, "v")}\"", _ => "" })), MostWebTables);

    /// <summary>A parameter of a connection nothing uses yet: what the user is asked, or the value.</summary>
    void ConnectionParameter(XElement parameter)
    {
        Segments(Words(parameter, "name"));
        var value = Text(parameter, "parameterType") == "value" ? 1 : 0;
        output.U16(value).U16(Whole(parameter, "sqlType", short.MinValue, short.MaxValue) ?? 0).U16(parameter.Attribute("name") == null ? 1 : 0);
        if (value == 0)
        {
            Segments(Words(parameter, "prompt"));
            return;
        }
        var kind = ParameterValue(parameter);
        output.U16(kind);
        switch (kind)
        {
            case 1:
                output.F64(Number(parameter, "double") ?? 0);
                break;
            case 4:
                output.U8(Flag(parameter, "boolean") ? 1 : 0).Zeros(7);
                break;
            case 0x800:
                output.I32(Whole(parameter, "integer", int.MinValue) ?? 0).I32(0);
                break;
            default:
                output.Zeros(8);
                Segments(Words(parameter, "string"));
                break;
        }
    }

    /// <summary>What a parameter's value is, by the number of its kind: a number (1), a text (2), a logical value (4), a whole number (0x800).</summary>
    static int ParameterValue(XElement parameter) => parameter.Attribute("double") != null ? 1 : parameter.Attribute("boolean") != null ? 4 : parameter.Attribute("integer") != null ? 0x800 : 2;

    // ------------------------------------------------------------------------------------------------------------
    // A connection with what uses it

    /// <summary>
    /// The query a range or the data of a pivot table came by ([MS-XLS] 2.4.80 DbQuery): the kind of its source, then its
    /// command, the address of an ODBC source or a page, and the parameters, each a record with its name and one with what it
    /// is: something the user is asked, a value, or a cell of a sheet.
    /// </summary>
    void Query(BiffWriter records, XElement? connection, int sheet)
    {
        var (data, web) = (Child(connection, "dbPr"), Child(connection, "webPr"));
        var kind = Whole(connection, "type", 1, 7) ?? 5;
        var command = Pieces(Words(web ?? data, web != null ? "url" : "command"), CommandPiece);
        var post = Pieces(Words(web, "post"), CommandPiece);
        var kept = Pieces(Words(data, "serverCommand"), CommandPiece);
        var address = kind == 1 ? Pieces(Words(data, "connection"), CommandPiece) : [];
        var parameters = Children(Child(connection, "parameters"), "parameter").ToList();
        records.Begin(Rt.DbQuery).U16(kind | (kind == 1 ? 8 : 0) | (data != null ? 0x10 : 0) | (kept.Count > 0 ? 0x20 : 0) | (web != null ? 0x40 : 0) | (Flag(connection, "savePassword") ? 0x80 : 0)
            | (Flag(web, "htmlTables") ? 0x100 : 0));
        records.U16(parameters.Count).U16(command.Count).U16(post.Count).U16(kept.Count).U16(address.Count).End();
        void Strings(List<string> pieces)
        {
            foreach (var piece in pieces)
                records.Begin(Rt.SxString).Text(piece).End();
        }
        Strings(command);
        Strings(web != null ? post : address);
        foreach (var parameter in parameters)
        {
            records.Begin(Rt.SxString).Text(SheetRecords.Cut(Words(parameter, "name"), 255)).End();
            var where = Text(parameter, "parameterType") == "cell" ? Encode(Text(parameter, "cell") ?? "", TokenPlace.Name, sheet, 0, 0) : null;
            var what = Text(parameter, "parameterType") switch { "cell" when where != null => 2, "value" => 1, _ => 0 };
            // The bit beside it is there unless the user's own words ask for the value.
            records.Begin(Rt.DbQuery).U16(Whole(parameter, "sqlType", short.MinValue, short.MaxValue) ?? 0).U16(what | (parameter.Attribute("prompt") == null ? 8 : 0));
            var value = what == 1 ? ParameterValue(parameter) : 0;
            records.U16(value).U16(value == 4 && Flag(parameter, "boolean") ? 1 : 0);
            if (what == 2)
                records.U16(where!.Value.Parsed.Length).Bytes(where.Value.Parsed);
            else if (value == 1)
                records.F64(Number(parameter, "double") ?? 0);
            else if (value == 0x800)
                records.I32(Whole(parameter, "integer", int.MinValue) ?? 0);
            else if (value != 4)
                records.Text(SheetRecords.Cut(Words(parameter, what == 1 ? "string" : "prompt"), 255)).U8(0);
            records.End();
        }
        Strings(kept);
    }

    /// <summary>
    /// What Excel 2000 and later added to a query ([MS-XLS] 2.4.81 DBQueryExt): the tables of a page, the shape of a text
    /// file, the connection strings of OLE DB in pieces.
    /// </summary>
    void QueryExtension(BiffWriter records, XElement? connection)
    {
        var (web, text) = (Child(connection, "webPr"), Child(connection, "textPr"));
        var kind = Whole(connection, "type", 1, 7) ?? 5;
        var tables = WebTables(web);
        var olap = Child(connection, "olapPr");
        List<(int Marks, string Text)> strings = kind == 5 ? [(0, Words(Child(connection, "dbPr"), "connection"))] : [];
        if (kind == 5 && Words(olap, "localConnection") is { Length: > 0 } local)
            strings.Add((2, local));
        var parameters = Children(Child(connection, "parameters"), "parameter").ToList();
        // The versions of files of this kind are those up to 2003 and one after (measured).
        var version = Math.Min(4, Whole(connection, "refreshedVersion") ?? 0);
        records.Begin(Rt.DbQueryExt, Rt.ContinueFrt).U16(Rt.DbQueryExt).U16(0).U16(kind).U16(ConnectionMarks(connection)).U16(CommandMarks(connection)).U16((kind == 6 ? 1 : 0) | (tables != null ? 2 : 0));
        records.U8(version).U8(version).U8(0).U8(0).U16(0).U16(strings.Count).U16(0).U16(Whole(connection, "interval", 0, 0x7FFF) ?? 0).U16(web == null ? 0 : PageFormat(web)).U16(parameters.Count);
        foreach (var parameter in parameters)
            records.U16(Text(parameter, "parameterType") switch { "cell" => 2 | (Flag(parameter, "refreshOnChange") ? 8 : 0), "value" => 1, _ => 0 });
        records.End();
        if (tables != null)
            Extra(tables);
        foreach (var (marks, words) in strings)
        {
            var pieces = Pieces(words, ConnectionPiece);
            records.Begin(Rt.OleDbConn).U16(Rt.OleDbConn).U16(0).U16(marks).U16(Math.Max(1, pieces.Count)).I32(0).End();
            if (pieces.Count == 0)
                pieces.Add("");
            foreach (var piece in pieces)
                Extra(piece);
        }
        if (kind == 6)
        {
            records.Begin(Rt.TxtQry);
            TextQuery(records, text);
            records.End();
        }

        // Twelve bytes at least.
        void Extra(string piece)
        {
            records.Begin(Rt.ExtString).U16(Rt.ExtString).U16(0).Text(piece);
            records.Zeros(Math.Max(0, 12 - records.Size)).End();
        }
    }

    /// <summary>The kinds of columns of a text file by their numbers ([MS-XLS] 2.5.273).</summary>
    static readonly string[] TextFields = ["general", "text", "MDY", "DMY", "YMD", "MYD", "DYM", "YDM", "skip", "EMD"];

    /// <summary>The shape of a text file that is read as a table ([MS-XLS] 2.4.330 TxtQry), with the head of the record, which stands in a connection, too.</summary>
    static void TextQuery(BiffWriter records, XElement? text)
    {
        var fields = Children(Child(text, "textFields"), "textField").Take(256).ToList();
        var kind = Text(text, "fileType") switch { "mac" => 0, "dos" => 2, _ => 1 };
        static char Mark(XElement? text, string name, char usual) => Words(text, name) is { Length: > 0 } given ? given[0] : usual;
        var custom = Mark(text, "delimiter", '\0');
        // The page of characters has Excel's own numbers, of which 1 is that of Windows.
        records.U16(Rt.TxtQry).U16(0).U16(1 | (Flag(text, "delimited", true) ? 2 : 0) | kind << 2 | (Flag(text, "prompt", true) ? 0x10 : 0) | (Whole(text, "codePage") is null or 1252 ? 0x8020 : 0)).U16(0);
        records.I32(Whole(text, "firstRow", 1) ?? 1);
        records.U8(SheetRecords.Marks(text, ("tab", 1, true), ("space", 2, false), ("comma", 4, false), ("semicolon", 8, false), ("consecutive", 0x20, false)) | (custom != '\0' ? 0x10 : 0)
            | Text(text, "qualifier") switch { "singleQuote" => 1, "none" => 2, _ => 0 } << 6);
        records.U16(custom).U8(0).I32(Math.Max(1, fields.Count)).U8(Mark(text, "decimal", '.')).U8(Mark(text, "thousands", ','));
        foreach (var field in fields)
            records.I32(Math.Max(0, Array.IndexOf(TextFields, Text(field, "type") ?? "general"))).I32(Whole(field, "position") ?? 0);
        if (fields.Count == 0)
            records.Zeros(8);
        records.Text(SheetRecords.Cut(Words(text, "sourceFile"), 255));
    }
}
