using System.Text;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

// The connections to data elsewhere. Since Excel 2007 the globals have a record for each ([MS-XLS] 2.4.84 DConn); of one
// that is in use the command, the connection string and the parameters stand with what uses it, a range or the data of a
// pivot table, as they did before there were such records.
sealed partial class LaterParts
{
    /// <summary>A connection as the file has it: its element, and the range or map by its name or the stream of a pivot table's data that uses it.</summary>
    sealed class ConnectionRead
    {
        public required XElement Element;
        public string? User;
        public int Stream;

        public int Number => (int)Element.Attribute("id")!;
    }

    readonly List<ConnectionRead> connections = [];

    /// <summary>The newest version data of this format are refreshed by: what later ones wrote is said to be of this one (measured: 6 and 8 are 4).</summary>
    const byte Newest = 4;

    /// <summary>
    /// Reads the connections and adds those only a range or a pivot table knows (files of Excel 2003 and before). Excel numbers
    /// them in the order of their names, whatever order the file has them in (measured).
    /// </summary>
    void Connections(List<SheetRecords> sheets)
    {
        foreach (var record in globals.Where(r => r.Type == Rt.DConn))
            Try(() => connections.Add(Connection(record)));
        foreach (var sheet in sheets)
        {
            Try(sheet.FindQueries);
            Try(sheet.FindPivots);
        }
        PivotConnections();
        if (connections.Count == 0)
            return;
        var ordered = connections.OrderBy(c => (string?)c.Element.Attribute("name"), StringComparer.OrdinalIgnoreCase).ToList();
        for (var i = 0; i < ordered.Count; i++)
            ordered[i].Element.SetAttributeValue("id", Said(i + 1));
        SheetParts.Add(package, BookPart, "/xl/connections.xml", Bytes(With(Element("connections"), ordered.Select(c => c.Element))), Office + "/connections", ContentType + "connections+xml");
    }

    /// <summary>The connection of a range by its name as a DConn record says it, or of a pivot table's data by its stream; made of the query itself where no record names it.</summary>
    ConnectionRead Connection(string user, int stream, QueryRead query)
    {
        var connection = connections.Find(c => stream > 0 ? c.Stream == stream : string.Equals(c.User, user, StringComparison.OrdinalIgnoreCase));
        if (connection == null)
        {
            // That of a range has the range's name; that of a pivot table the name of the file with the data, else Excel's word for one in the user's language (measured).
            var called = stream == 0 ? user[(user.LastIndexOf('!') + 1)..] : FileName(query.File) is { Length: > 0 } file ? file : "Connection";
            var name = called;
            for (var n = 1; connections.Exists(c => string.Equals((string?)c.Element.Attribute("name"), Said(name), StringComparison.OrdinalIgnoreCase)); n++)
                name = called + Said(n);
            connections.Add(connection = new() { Element = query.Connection(name), User = stream > 0 ? null : user, Stream = stream });
        }
        query.Complete(connection.Element);
        return connection;

        static string FileName(string path)
        {
            var name = path[(path.LastIndexOfAny(['\\', '/']) + 1)..];
            return name.LastIndexOf('.') is > 0 and var dot ? name[..dot] : name;
        }
    }

    /// <summary>One connection of the globals.</summary>
    static ConnectionRead Connection(BiffRecord record)
    {
        record.Position = 4;
        var (kind, flags, count) = (record.U16(), record.U16(), record.U16());
        record.Skip(2);
        var (marks, command) = (record.U16(), record.U16());
        record.Skip(1);
        var (refreshed, least, interval, format, method, credentials) = (record.U8(), record.U8(), record.U16(), record.U16(), record.I32(), record.U8());
        record.Skip(1);
        var (source, file, name, description, single) = (Segments(record), Segments(record), Segments(record), Segments(record), Segments(record));
        var tables = (flags & 4) != 0 ? Segments(record) : null;
        var element = Element("connection", ("id", 0), ("sourceFile", Given(source)), ("odcFile", Given(file)), ("keepAlive", Bit(marks, 1)), ("interval", Unless(interval, 0)), ("name", Given(name)),
            ("description", Given(description)), ("type", kind), ("reconnectionMethod", method is 1 or 2 ? method + 1 : null), ("refreshedVersion", Math.Min(refreshed, Newest)),
            ("minRefreshableVersion", Unless(Math.Min(least, Newest), 0)),
            ("savePassword", Bit(flags, 1)), ("new", Bit(marks, 2)), ("deleted", Bit(flags, 8)), ("onlyUseConnectionFile", Bit(flags, 0x20)), ("background", Bit(flags, 0x40)), ("refreshOnLoad", Bit(flags, 0x80)),
            ("saveData", Bit(flags, 0x100)), ("credentials", credentials switch { 1 => "none", 2 => "stored", 3 => "prompt", _ => null }), ("singleSignOnId", Given(single)));
        var parameters = Element("parameters", ("count", count));
        for (var i = 0; i < count; i++)
            parameters.Add(Parameter(record));
        var (address, local, rows) = ("", "", 0);
        XElement? web = null;
        switch (kind)
        {
            case 1:
                address = Segments(record);
                break;
            case 4:
                web = Web(marks, command, (flags & 2) != 0, format, tables, Sequence(record), Sequence(record));
                element.Add(web);
                break;
            case 5:
            {
                rows = record.I32();
                var kinds = new int[Math.Min((int)record.U16(), 4)];
                for (var i = 0; i < 4; i++)
                {
                    if (record.U16() is var what && i < kinds.Length)
                        kinds[i] = what;
                }
                record.Skip(2);
                // With the password (0, 2) and without it (1, 3).
                foreach (var what in kinds)
                {
                    var text = Segments(record);
                    if (what is 0 or 1 && address.Length == 0)
                        address = text;
                    else if (what is 2 or 3 && local.Length == 0)
                        local = text;
                }
                break;
            }
            case 6:
                element.Add(TextQuery(record));
                break;
        }
        if (kind is 1 or 2 or 3 or 5)
        {
            element.AddFirst(Element("dbPr", ("connection", address), ("command", Given(Sequence(record))), ("serverCommand", Given(Sequence(record))), ("commandType", kind == 5 ? Unless(command & 7, 2) : null)));
            if (kind == 5 && Cube(command, local, rows) is { } cube)
                element.Add(cube);
        }
        else
        {
            Sequence(record);
            Sequence(record);
        }
        if (Sequence(record) is { Length: > 0 } page)
            web?.SetAttributeValue("editPage", Said(page));
        if (count > 0)
            element.Add(parameters);
        var by = record.U8();
        return new() { Element = element, User = by == 1 ? Segments(record) : null, Stream = by == 2 ? record.U16() : 0 };
    }

    /// <summary>A text in pieces: how long it is, then texts until it is whole ([MS-XLS] 2.5.297).</summary>
    static string Segments(BiffRecord record)
    {
        var length = record.I32();
        if (length <= 0)
            return "";
        var text = new StringBuilder();
        while (text.Length < length)
        {
            var piece = record.XLUnicodeString();
            if (piece.Length == 0)
                throw new InvalidDataException("A text of a connection ends too early.");
            text.Append(piece);
        }
        return text.ToString();
    }

    /// <summary>A command or an address, in more texts than one where it is long.</summary>
    static string Sequence(BiffRecord record)
    {
        var text = new StringBuilder();
        for (var count = record.U16(); count > 0; count--)
            text.Append(Segments(record));
        return text.ToString();
    }

    /// <summary>How a page is read ([MS-XLS] 2.5.60 ConnGrbitDbtWeb), and which of its tables are.</summary>
    static XElement Web(int marks, int command, bool tablesOnly, int format, string? tables, string address, string post)
    {
        var web = Element("webPr", ("xml", Bit(marks, 0x80)), ("sourceData", Bit(marks, 4)), ("parsePre", Bit(command, 1)), ("consecutive", Bit(command, 2)), ("firstRow", Bit(command, 4)), ("xl97", Bit(command, 8)),
            ("textDates", Bit(command, 0x10)), ("xl2000", Bit(command, 0x20)), ("url", Given(address)), ("post", Given(post)), ("htmlTables", tablesOnly ? true : null),
            ("htmlFormat", format switch { 3 => "all", 2 => "rtf", _ => null }));
        if (tables is not { Length: > 0 })
            return web;
        // The tables by their numbers or, in quotation marks, their names.
        var list = Element("tables");
        for (var at = 0; at < tables.Length; at++)
        {
            var quoted = tables[at] == '"';
            var end = tables.IndexOf(quoted ? '"' : ',', at + (quoted ? 1 : 0));
            var text = tables[(quoted ? at + 1 : at)..(end < 0 ? tables.Length : end)];
            list.Add(quoted ? Element("s", ("v", text)) : text.Length > 0 && text.All(char.IsAsciiDigit) ? Element("x", ("v", text)) : Element("m"));
            at = end < 0 ? tables.Length : quoted ? end + 1 : end;
        }
        list.SetAttributeValue("count", Said(list.Elements().Count()));
        web.Add(list);
        return web;
    }

    /// <summary>What a connection to a cube says more ([MS-XLS] 2.5.59 ConnGrbitDbtOledb); null for a connection to anything else.</summary>
    static XElement? Cube(int command, string local, int rows) =>
        (command & 7) != 1 && (command & 0x3F8) == 0 && local.Length == 0 && rows == 0 ? null : Element("olapPr", ("local", Bit(command, 8)), ("localConnection", Given(local)),
            ("localRefresh", (command & 0x10) != 0 ? false : null), ("sendLocale", Bit(command, 0x20)), ("rowDrillCount", Unless(rows, 0)), ("serverFill", Bit(command, 0x80, true)),
            ("serverNumberFormat", Bit(command, 0x40, true)), ("serverFont", Bit(command, 0x200, true)), ("serverFontColor", Bit(command, 0x100, true)));

    /// <summary>The kinds of columns of a text file by their numbers ([MS-XLS] 2.5.273 TxtWf).</summary>
    static readonly string?[] TextFields = [null, "text", "MDY", "DMY", "YMD", "MYD", "DYM", "YDM", "skip", "EMD"];

    /// <summary>The shape of a text file that is read as a table ([MS-XLS] 2.4.330 TxtQry), from the head of its record on.</summary>
    static XElement TextQuery(BiffRecord record)
    {
        record.Skip(4);
        var flags = record.U16();
        record.Skip(2);
        var (first, marks, custom) = (record.I32(), record.U8(), (char)record.U16());
        record.Skip(1);
        var (count, point, thousands) = (record.I32(), (char)record.U8(), (char)record.U8());
        var fields = Element("textFields", ("count", Unless(count, 1)));
        for (; count > 0 && record.Remaining >= 8; count--)
        {
            var (kind, position) = (record.I32(), record.I32());
            fields.Add(Element("textField", ("type", (uint)kind < (uint)TextFields.Length ? TextFields[kind] : null), ("position", Unless(position, 0))));
        }
        return With(Element("textPr", ("prompt", Bit(flags, 0x10, true)), ("fileType", (flags >> 2 & 3) switch { 0 => "mac", 2 => "dos", _ => null }), ("codePage", CodePages.Of(flags)),
            ("firstRow", Unless(first, 1)), ("sourceFile", Given(record.XLUnicodeString())), ("delimited", Bit(flags, 2, true)), ("decimal", point != '.' ? point.ToString() : null),
            ("thousands", thousands != ',' ? thousands.ToString() : null), ("tab", Bit(marks, 1, true)), ("space", Bit(marks, 2)), ("comma", Bit(marks, 4)), ("semicolon", Bit(marks, 8)),
            ("consecutive", Bit(marks, 0x20)), ("qualifier", (marks >> 6) switch { 1 => "singleQuote", 2 => "none", _ => null }), ("delimiter", (marks & 0x10) != 0 && custom != 0 ? custom.ToString() : null)),
            fields.HasElements ? fields : null);
    }

    /// <summary>A parameter of a connection nothing uses ([MS-XLS] 2.5.78 DConnParameter): what the user is asked, or a value.</summary>
    static XElement Parameter(BiffRecord record)
    {
        var name = Segments(record);
        var (what, kind, unnamed) = (record.U16() & 7, (short)record.U16(), (record.U16() & 1) != 0);
        var parameter = Element("parameter", ("name", unnamed ? null : Given(name)), ("sqlType", Unless(kind, 0)), ("parameterType", what == 1 ? "value" : null));
        if (what != 1)
        {
            parameter.SetAttributeValue("prompt", Given(Segments(record)) is { } prompt ? Said(prompt) : null);
            return parameter;
        }
        var value = record.U16();
        var end = record.Position + 8;
        Valued(parameter, value, value == 1 ? record.F64() : value == 0x800 ? record.I32() : record.U8(), "");
        record.Position = end;
        if (value == 2)
            Valued(parameter, value, 0, Segments(record));
        return parameter;
    }

    /// <summary>Gives a parameter its value: a number (1), a text (2), a logical value (4) or a whole number (0x800).</summary>
    static void Valued(XElement parameter, int kind, double number, string text)
    {
        var (name, value) = kind switch { 1 => ("double", (object)number), 4 => ("boolean", number != 0), 0x800 => ("integer", (int)number), _ => ("string", text) };
        parameter.SetAttributeValue(name, Said(value));
    }

    // ------------------------------------------------------------------------------------------------------------
    // The query of a range or a pivot table

    /// <summary>What stands with a range or the data of a pivot table of the way its data come ([MS-XLS] 2.4.80 DbQuery, 2.4.81 DBQueryExt).</summary>
    sealed class QueryRead
    {
        public int Kind, Flags, Marks, Command, Version, Interval, Format;

        /// <summary>The command or the address of a page, what is sent to the page, the command as it was without its parameters, the address of an ODBC source.</summary>
        public string Text = "", Post = "", Server = "", Address = "", Local = "";

        /// <summary>The file the data are read from, and the one the connection was made with, which the data of a pivot table say.</summary>
        public string File = "", Made = "";
        public string? Tables;
        public XElement? TextFile;
        public List<XElement> Parameters = [];

        /// <summary>What the range or the data of the pivot table say of fetching them.</summary>
        public bool Background, OnLoad, Kept = true;

        /// <summary>A connection of its own, as Excel makes one of a file without such records.</summary>
        public XElement Connection(string name)
        {
            var element = LaterParts.Element("connection", ("id", 0), ("sourceFile", Given(File)), ("odcFile", Given(Made)), ("keepAlive", Bit(Marks, 1)), ("interval", Unless(Interval, 0)), ("name", name), ("type", Kind), ("refreshedVersion", Version),
                ("savePassword", Bit(Flags, 0x80)), ("new", Bit(Marks, 2)), ("background", Background ? true : null), ("refreshOnLoad", OnLoad ? true : null), ("saveData", Kept ? true : null));
            if (Kind == 4)
                element.Add(Web(Marks, Command, (Flags & 0x100) != 0, Format, Tables, "", ""));
            else if (Kind == 6)
                element.Add(TextFile);
            else
            {
                element.Add(LaterParts.Element("dbPr", ("connection", ""), ("commandType", Kind == 5 ? Unless(Command & 7, 2) : null)));
                if (Kind == 5)
                    element.Add(Cube(Command, "", 0));
            }
            return element;
        }

        /// <summary>Gives a connection what stands here of it: its address, its command and its parameters.</summary>
        public void Complete(XElement connection)
        {
            void Set(XElement? element, string name, string text)
            {
                if (element != null && text.Length > 0 && string.IsNullOrEmpty((string?)element.Attribute(name)))
                    element.SetAttributeValue(name, Said(text));
            }
            if (connection.Element(Main + "webPr") is { } web)
            {
                Set(web, "url", Text);
                Set(web, "post", Post);
            }
            else
            {
                var data = connection.Element(Main + "dbPr");
                Set(data, "connection", Address);
                Set(data, "command", Text);
                Set(data, "serverCommand", Server);
                Set(connection.Element(Main + "olapPr"), "localConnection", Local);
            }
            if (Parameters.Count > 0 && connection.Element(Main + "parameters") == null)
                connection.Add(With(LaterParts.Element("parameters", ("count", Parameters.Count)), Parameters));
        }
    }

    /// <summary>Reads the query from its DbQuery record on; the place moves to the last record of it.</summary>
    QueryRead? Query(List<BiffRecord> records, ref int at, int sheet)
    {
        if (at >= records.Count || records[at].Type != Rt.DbQuery)
            return null;
        var record = records[at];
        record.Position = 0;
        var query = new QueryRead { Flags = record.U16() };
        query.Kind = Math.Max(1, query.Flags & 7);
        var (parameters, command, post, server, address) = (record.U16(), record.U16(), record.U16(), record.U16(), record.U16());
        var place = at;
        string Strings(int count)
        {
            var text = new StringBuilder();
            for (; count > 0 && place + 1 < records.Count && records[place + 1].Type == Rt.SxString; count--)
            {
                var piece = records[++place];
                piece.Position = 0;
                text.Append(piece.XLUnicodeString());
            }
            return text.ToString();
        }
        (query.Text, query.Post, query.Address) = (Strings(command), Strings(post), Strings(address));
        for (; parameters > 0 && place + 2 < records.Count && records[place + 1].Type == Rt.SxString && records[place + 2].Type == Rt.DbQuery; parameters--)
        {
            var name = Strings(1);
            query.Parameters.Add(Parameter(records[++place], name, sheet));
        }
        query.Server = Strings(server);
        at = place;
        return query;
    }

    /// <summary>One parameter ([MS-XLS] 2.4.190 ParamQry): something the user is asked, a value, or a cell of a sheet.</summary>
    XElement Parameter(BiffRecord record, string name, int sheet)
    {
        record.Position = 0;
        var (kind, flags, value, truth) = ((short)record.U16(), record.U16(), record.U16(), record.U16() != 0);
        var what = flags & 3;
        var parameter = Element("parameter", ("name", Given(name)), ("sqlType", Unless(kind, 0)), ("parameterType", what switch { 1 => "value", 2 => "cell", _ => null }));
        switch (what)
        {
            case 1:
                Valued(parameter, value, value switch { 1 => record.F64(), 4 => truth ? 1 : 0, 0x800 => record.I32(), _ => 0 }, value is 1 or 4 or 0x800 ? "" : record.XLUnicodeString());
                break;
            case 2:
                if (Decoder.Text(new XlsFormula(record.Bytes(record.U16()).ToArray(), []), FormulaPlace.Name, sheet, 0, 0) is { } cell)
                    parameter.SetAttributeValue("cell", Said(cell));
                break;
            default:
                if (record.Remaining >= 3 && Given(record.XLUnicodeString()) is { } prompt)
                    parameter.SetAttributeValue("prompt", Said(prompt));
                break;
        }
        return parameter;
    }

    /// <summary>What Excel 2000 and later say more of a query, from the DBQueryExt record on.</summary>
    static void QueryExtension(List<BiffRecord> records, ref int at, QueryRead query)
    {
        var record = records[at];
        record.Position = 4;
        record.Skip(2);
        (query.Marks, query.Command) = (record.U16(), record.U16());
        var flags = record.U16();
        record.Skip(1);
        query.Version = record.U8();
        record.Skip(1 + 1 + 2);
        var strings = record.U16();
        record.Skip(2);
        (query.Interval, query.Format) = (record.U16(), record.U16());
        var count = record.U16();
        for (var i = 0; i < count && i < query.Parameters.Count; i++)
        {
            if ((record.U16() & 0xB) == 0xA)
                query.Parameters[i].SetAttributeValue("refreshOnChange", "1");
        }
        var place = at;
        string? Next(ushort type)
        {
            if (place + 1 >= records.Count || records[place + 1].Type != type)
                return null;
            var more = records[++place];
            more.Position = 4;
            return type == Rt.ExtString ? more.XLUnicodeString() : "";
        }
        if ((flags & 2) != 0)
            query.Tables = Next(Rt.ExtString);
        // The specification has the text's record before the connection strings.
        if ((flags & 1) != 0 && Next(Rt.TxtQry) != null)
        {
            records[place].Position = 0;
            query.TextFile = TextQuery(records[place]);
        }
        for (; strings > 0 && Next(Rt.OleDbConn) != null; strings--)
        {
            var local = (records[place].U16() & 2) != 0;
            var text = new StringBuilder();
            for (var pieces = records[place].U16(); pieces > 0 && Next(Rt.ExtString) is { } piece; pieces--)
                text.Append(piece);
            if (local)
                query.Local = text.ToString();
            else if (query.Address.Length == 0)
                query.Address = text.ToString();
        }
        if ((flags & 1) != 0 && query.TextFile == null && Next(Rt.TxtQry) != null)
        {
            records[place].Position = 0;
            query.TextFile = TextQuery(records[place]);
        }
        at = place;
    }

    // ------------------------------------------------------------------------------------------------------------
    // The ranges that show what a connection fetched

    sealed partial class SheetRecords
    {
        /// <summary>The queries of the sheet: what is said of the range, the connection, the number of the table the range is (0 for none).</summary>
        readonly List<(XElement Element, ConnectionRead Connection, int Table)> queries = [];

        /// <summary>Finds the ranges with a query ([MS-XLS] 2.1.7.20.5 QUERYTABLE).</summary>
        public void FindQueries()
        {
            for (var at = 0; at < records.Count; at++)
            {
                if (records[at].Type == Rt.Qsi)
                    Try(() => QueryTable(ref at));
            }
        }

        void QueryTable(ref int at)
        {
            var record = records[at];
            record.Position = 0;
            var (flags, look, applied) = (record.U16(), record.U16(), record.U16());
            record.Skip(4);
            var name = record.XLUnicodeString();
            var element = Element("queryTable", ("name", name), ("headers", Bit(flags, 1, true)), ("rowNumbers", Bit(flags, 2)), ("disableRefresh", Bit(flags, 4)), ("backgroundRefresh", Bit(flags, 8, true)),
                ("firstBackgroundRefresh", Bit(flags, 0x10)), ("refreshOnLoad", Bit(flags, 0x20)), ("growShrinkType", (flags & 0x2000) != 0 ? "overwriteClear" : (flags & 0x40) != 0 ? null : "insertClear"),
                ("fillFormulas", Bit(flags, 0x80)), ("removeDataOnSave", (flags & 0x200) == 0 ? true : null), ("disableEdit", Bit(flags, 0x400)), ("connectionId", 0), ("autoFormatId", look),
                ("applyNumberFormats", (applied & 1) != 0), ("applyBorderFormats", (applied & 8) != 0), ("applyFontFormats", (applied & 2) != 0), ("applyPatternFormats", (applied & 0x10) != 0),
                ("applyAlignmentFormats", (applied & 4) != 0), ("applyWidthHeightFormats", (applied & 0x20) != 0));
            var place = at + 1;
            if (owner.Query(records, ref place, index) is not { } query)
                return;
            (query.Background, query.OnLoad, query.Kept) = ((flags & 8) != 0, (flags & 0x20) != 0, (flags & 0x200) != 0);
            at = place;
            var table = 0;
            for (place++; place < records.Count; place++)
            {
                switch (records[place].Type)
                {
                    case Rt.QsiSxTag:
                        records[place].Position = 8;
                        var tag = records[place].U32();
                        foreach (var (attribute, bit) in new[] { ("preserveFormatting", 1), ("adjustColumnWidth", 2) })
                        {
                            if ((tag & bit) == 0)
                                element.SetAttributeValue(attribute, "0");
                        }
                        break;
                    case Rt.DbQueryExt:
                        QueryExtension(records, ref place, query);
                        break;
                    case Rt.Qsir:
                        table = QueryFields(element, ref place);
                        break;
                    default:
                        place = records.Count;
                        continue;
                }
                at = place;
            }
            // That formulas beside the data go on for new rows says a table of its columns (measured).
            if (table > 0)
                element.SetAttributeValue("fillFormulas", null);
            queries.Add((element, owner.Connection($"{Sheet.Name}!{name}", 0, query), table));
        }

        /// <summary>The columns of a query as they were fetched last ([MS-XLS] 2.4.210 Qsir, 2.4.209 Qsif), and those the user took away; gives the number of the table.</summary>
        int QueryFields(XElement query, ref int at)
        {
            var record = records[at];
            record.Position = 12;
            // How long this record is and those of the columns, without what older versions had not: the number of the table.
            var (size, fieldSize) = (record.U16(), record.U16());
            var flags = record.I32();
            record.Skip(4);
            var (count, deleted, next, left, right) = (record.I32(), record.I32(), record.I32(), record.U16(), record.U16());
            var table = size >= 28 ? record.I32() : 0;
            var away = Element("queryTableDeletedFields", ("count", deleted));
            for (; deleted > 0 && record.Remaining >= 3; deleted--)
                away.Add(Element("deletedField", ("name", record.XLUnicodeString())));
            var fields = Element("queryTableFields", ("count", count));
            for (; count > 0 && at + 1 < records.Count && records[at + 1].Type == Rt.Qsif; count--)
            {
                var field = records[++at];
                field.Position = 4;
                var (marks, number, column) = (field.I32(), field.I32(), fieldSize >= 12 ? field.I32() : 0);
                fields.Add(Element("queryTableField", ("id", number), ("name", Given(field.XLUnicodeString())), ("dataBound", Bit(marks, 1) != null ? false : null), ("rowNumbers", Bit(marks, 0x800)),
                    ("fillFormulas", Bit(marks, 2)), ("clipped", Bit(marks, 0x1_0000)), ("tableColumnId", Unless(column, 0))));
            }
            query.Add(With(Element("queryTableRefresh", ("preserveSortFilterLayout", Bit(flags, 1, true)), ("fieldIdWrapped", Bit(flags, 0x80_0000)), ("headersInLastRefresh", Bit(flags, 0x200_0000, true)),
                ("nextId", Unless(next, 1)), ("unboundColumnsLeft", Unless(left, 0)), ("unboundColumnsRight", Unless(right, 0))), fields, away.HasElements ? away : null));
            return table;
        }

        /// <summary>Adds the parts of the queries: those of tables belong to their tables, the others to the sheet.</summary>
        void QueryTables()
        {
            foreach (var (element, connection, table) in queries)
            {
                element.SetAttributeValue("connectionId", Said(connection.Number));
                var source = table > 0 ? tables.GetValueOrDefault(table)?.Part : part;
                if (source != null)
                    SheetParts.Add(owner.package, source, SheetParts.Free(owner.package, "/xl/queryTables/queryTable", ".xml"), Bytes(element), Office + "/queryTable", ContentType + "queryTable+xml");
            }
        }
    }
}
