using System.Globalization;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// The connections of a workbook to data outside ([MS-XLSB] 2.1.7.24): databases, cubes, web pages and text files, what
/// they ask for and how often; and the ranges that hold what they answered (query tables, 2.1.7.41).
/// </summary>
static class ConnectionShapes
{
    /// <summary>Texts that are in a record only where a flag before them says so, in the order of the flags.</summary>
    static ulong Optional(Exchange x, int size, string attributes, ulong always = 0)
    {
        if (!x.Writes)
            return x.There(size, attributes);
        ulong bits = always;
        var bit = 0;
        foreach (var name in attributes.Split(' '))
        {
            if (name != "-" && x.Attribute(name) != null)
                bits |= 1ul << bit;
            bit++;
        }
        x.Put(size, bits);
        return bits;
    }

    static readonly Shape Database = new("dbPr", Brt.BeginECDbProps, Brt.EndECDbProps, x =>
    {
        x.U32("commandType", 2);
        var there = Optional(x, 1, "serverCommand command");
        x.Text("connection");
        x.Text((there & 2) != 0, "command");
        x.Text((there & 1) != 0, "serverCommand");
    });

    static readonly Shape Cube = new("olapPr", Brt.BeginECOlapProps, Brt.EndECOlapProps, x =>
    {
        x.Flags(1, "local ^!localRefresh !serverFill !serverFontColor !serverFont !serverNumberFormat sendLocale -");
        x.U32("rowDrillCount");
        var there = Optional(x, 1, "localConnection");
        x.Text((there & 1) != 0, "localConnection");
    });

    // ----------------------------------------------------------------------------------------------------------------
    // Web pages

    static readonly Shape Tables = new("tables", Brt.BeginEcWpTables, Brt.EndECWPTables, x =>
    {
        if (x.Writes)
            x.Records.I32(x.Element.Elements().Count());
        else
            x.I32("count");
    }, new Shape("m", Brt.PCDIMissing), new Shape("s", Brt.PCDIString, 0, x => x.Text("v")), new Shape("x", Brt.PCDIIndex, 0, x => x.U32("v")));

    static readonly Shape Web = new("webPr", Brt.BeginECWebProps, Brt.EndECWebProps, x =>
    {
        x.Flags(4, "htmlFormat/8=none|rtf|all xml sourceData parsePre consecutive firstRow xl97 textDates xl2000 htmlTables -15");
        var there = Optional(x, 1, "post editPage url");
        x.Text((there & 4) != 0, "url");
        x.Text((there & 1) != 0, "post");
        x.Text((there & 2) != 0, "editPage");
    }, Tables);

    // ----------------------------------------------------------------------------------------------------------------
    // Text files

    /// <summary>A character of the alphabet the format keeps separators in, one byte each.</summary>
    static void Character(Exchange x, string attribute, char otherwise)
    {
        if (x.Writes)
        {
            x.Records.U8(x.Attribute(attribute) is { } text && XString.Decode(text) is [var sign, ..] && sign <= 0xFF ? sign : otherwise);
            return;
        }
        var read = (char)x.U8(null);
        if (read != otherwise && read != 0)
            x.Markup.Escaped(attribute, read.ToString());
    }

    static void TextFile(Exchange x)
    {
        if (x.Writes)
        {
            var separator = x.Attribute("delimiter") is { } text && XString.Decode(text) is [var sign, ..] ? sign : '\0';
            x.Put(4, Exchange.Gather(x.Element, "fileType/2,1=mac|win|dos -10 !delimited !tab space comma semicolon consecutive qualifier/2=doubleQuote|singleQuote|none +1 !prompt -10")
                | (ulong)(CodePages.Number(x.Attribute("codePage")) & 0x3FF) << 2 | (separator != 0 ? 1ul << 22 : 0));
            x.Records.U16(separator);
        }
        else
        {
            var flags = BitConverter.ToUInt32(x.Bytes(4));
            var separator = (char)x.U16(null);
            var markup = x.Markup;
            markup.Flag("prompt", (flags >> 21 & 1) != 0, true).Attr("fileType", (flags & 3) switch { 0 => "mac", 2 => "dos", _ => null });
            if (CodePages.Page((int)(flags >> 2 & 0x3FF)) is { } page)
                markup.Attr("codePage", page);
            markup.Flag("delimited", (flags >> 12 & 1) != 0, true).Flag("tab", (flags >> 13 & 1) != 0, true).Flag("space", (flags >> 14 & 1) != 0).Flag("comma", (flags >> 15 & 1) != 0)
                .Flag("semicolon", (flags >> 16 & 1) != 0).Flag("consecutive", (flags >> 17 & 1) != 0)
                .Attr("qualifier", (flags >> 18 & 3) switch { 0 => null, 1 => "singleQuote", _ => "none" });
            if ((flags >> 22 & 1) != 0 && separator != 0)
                markup.Escaped("delimiter", separator.ToString());
        }
        x.U32("firstRow", 1);
        Character(x, "decimal", '.');
        Character(x, "thousands", ',');
        x.Text("sourceFile", "");
    }

    const string FieldTypes = "type/32=general|text|MDY|DMY|YMD|MYD|DYM|YDM|skip|EMD";

    static readonly Shape Text = new("textPr", Brt.BeginECTxtWiz, Brt.EndECTxtWiz, TextFile,
        new Shape("textFields", Brt.BeginECTWFldInfoLst, Brt.EndECTWFldInfoLst, x => x.Count("textField"), new Shape("textField", Brt.BeginECTwFldInfo, 0, x =>
        {
            x.Flags(4, FieldTypes);
            x.U32("position");
        })));

    // ----------------------------------------------------------------------------------------------------------------
    // Parameters

    static readonly Shape Parameter = new("parameter", Brt.BeginECParam, Brt.EndECParam, x =>
    {
        var kind = x.Flags(2, "parameterType/3=prompt|value|cell refreshOnChange -12") & 7;
        x.I16("sqlType");
        if (kind == 0)
        {
            var asks = x.Writes ? x.Attribute("prompt") != null : x.I32(null) != 0;
            if (x.Writes)
                x.Records.I32(asks ? 1 : 0);
            x.Text("name");
            x.Text(asks, "prompt");
            return;
        }
        if (x.Writes)
        {
            var (number, whole, truth) = (x.Attribute("double"), x.Attribute("integer"), x.Attribute("boolean"));
            x.Records.I32(kind == 2 ? 0 : number != null ? 1 : whole != null ? 0x800 : truth != null ? 4 : 2);
            x.Text("name");
            if (kind == 2)
                x.Formula("@cell", TokenPlace.Name, 0, 0);
            else if (number != null || whole != null)
                x.Records.F64(Exchange.Number("parameter", number ?? whole!));
            else if (truth != null)
                x.Records.U8(Exchange.Truth(truth) ? 1 : 0);
            else
                x.Text("string");
            return;
        }
        var type = x.I32(null);
        x.Text("name");
        if (kind == 2)
            x.Formula("@cell", TokenPlace.Name, 0, 0);
        else if (type == 2)
            x.Text("string");
        else if (type == 4)
            x.Markup.Attr("boolean", x.U8(null) != 0 ? "1" : "0");
        else
            x.F64(type == 1 ? "double" : "integer", null);
    });

    static readonly Shape Parameters = new("parameters", Brt.BeginECParams, Brt.EndECParams, x => x.Count("parameter"), Parameter);

    // ----------------------------------------------------------------------------------------------------------------
    // What newer versions added: connections of the data model

    static Shape Newer(string element, int begin, int end, Action<Exchange> fields, params Shape[] children) => new(element, begin, end, x =>
    {
        x.Header();
        fields(x);
    }, children);

    static readonly Shape ModelTables = new("x15:dbTables", Brt.BeginDbTables15, Brt.EndDbTables15, null, Newer("x15:dbTable", Brt.DbTable15, 0, x => x.Text("name")));

    static readonly Shape Connection15 = Newer("x15:connection", Brt.BeginExtConn15, Brt.EndExtConn15, x =>
    {
        if (x.Writes)
        {
            x.Flags(1, "- model excludeFromRefreshAll autoDelete usedByAddin -3");
            // A connection of the data model has none.
            x.Records.NullableText(x.Attribute("id") is { Length: > 0 } id ? XString.Decode(id) : null);
            return;
        }
        var flags = x.U8(null);
        x.Markup.Escaped("id", x.NullableText(null) ?? "").Flag("model", (flags & 2) != 0).Flag("excludeFromRefreshAll", (flags & 4) != 0).Flag("autoDelete", (flags & 8) != 0)
            .Flag("usedByAddin", (flags & 0x10) != 0);
    },
        Newer("x15:textPr", Brt.BeginECTxtWiz15, Brt.EndECTxtWiz15, TextFile,
            Newer("textFields", Brt.BeginECTWFldInfoLst15, Brt.EndECTWFldInfoLst15, x => x.Count("textField"), Newer("textField", Brt.BeginECTwFldInfo15, 0, x =>
            {
                x.Flags(4, FieldTypes);
                x.U32("position");
            }))),
        Newer("x15:modelTextPr", Brt.TextPr15, 0, x => x.Flags(1, "headers -7")),
        Newer("x15:rangePr", Brt.RangePr15, 0, x => x.NullableText("sourceName")),
        Newer("x15:oledbPr", Brt.BeginOledbPr15, Brt.EndOledbPr15, x => x.Text("connection", ""), ModelTables, Newer("x15:dbCommand", Brt.DbCommand15, 0, x => x.Text("text"))),
        Newer("x15:dataFeedPr", Brt.BeginDataFeedPr15, Brt.EndDataFeedPr15, x => x.Text("connection", ""), ModelTables))
        .Of(0xF03, "{DE250136-89BD-433C-8126-D09CA5730AF9}");

    static readonly Shape Connection14 = Newer("x14:connection", Brt.BeginExtConn14, Brt.EndExtConn14, x =>
    {
        x.Text("culture", "");
        x.Text("embeddedDataId", "");
    }, PivotCacheShapes.ConnectionMembers).Of(0xE02, "{D79990A0-CA42-45E3-83F4-45C500A0EAA5}");

    // ----------------------------------------------------------------------------------------------------------------

    static readonly Shape Connection = new("connection", Brt.BeginExtConnection, Brt.EndExtConnection, x =>
    {
        const string Flags = "keepAlive new deleted onlyUseConnectionFile background refreshOnLoad saveData -9";
        const string Credentials = "credentials/8=integrated|none|stored|prompt";
        if (x.Writes)
        {
            x.U8("refreshedVersion");
            x.U8("minRefreshableVersion");
            // The password stands in the connection's text, or it does not.
            x.Records.U8(x.Truth("savePassword", false) ? 1 : 2).U8(0);
            x.U16("interval");
            x.Flags(2, Flags);
            var there = Optional(x, 2, "sourceFile odcFile description - singleSignOnId", always: 8);
            x.U32("type");
            x.U32("reconnectionMethod", 1);
            x.U32("id");
            x.Flags(1, Credentials);
            x.Text((there & 1) != 0, "sourceFile");
            x.Text((there & 2) != 0, "odcFile");
            x.Text((there & 4) != 0, "description");
            x.Text("name");
            x.Text((there & 16) != 0, "singleSignOnId");
            return;
        }
        var (refreshed, least, password) = (x.U8(null), x.U8(null), x.U8(null));
        x.Skip(1);
        var (interval, flags, kept) = (x.U16(null), x.U16(null), x.U16(null));
        var (type, method, id, credentials) = (x.U32(null), x.U32(null), x.U32(null), x.U8(null));
        string? Kept(int bit) => (kept & bit) != 0 ? x.Text(null) : null;
        var (source, file, description) = (Kept(1), Kept(2), Kept(4));
        var name = x.Text(null);
        var signOn = Kept(16);
        x.Markup.Attr("id", id);
        x.Marked("xr16:uid");
        x.Markup.Escaped("sourceFile", source).Escaped("odcFile", file).Flag("keepAlive", (flags & 1) != 0).Attr("interval", interval, 0).Escaped("name", name.Length > 0 ? name : null)
            .Escaped("description", description).Attr("type", type).Attr("reconnectionMethod", method, 1u).Attr("refreshedVersion", refreshed).Attr("minRefreshableVersion", least, 0)
            .Flag("savePassword", password == 1).Flag("new", (flags & 2) != 0).Flag("deleted", (flags & 4) != 0).Flag("onlyUseConnectionFile", (flags & 8) != 0)
            .Flag("background", (flags & 0x10) != 0).Flag("refreshOnLoad", (flags & 0x20) != 0).Flag("saveData", (flags & 0x40) != 0)
            .Attr("credentials", credentials switch { 1 => "none", 2 => "stored", 3 => "prompt", _ => null }).Escaped("singleSignOnId", signOn);
    }, Database, Cube, Web, Text, Parameters, Connection14, Connection15)
    { Marked = 0x1104, Mark = "xr16:uid" };

    /// <summary>The connections of a workbook.</summary>
    public static readonly Shape Connections = new("connections", Brt.BeginExtConnections, Brt.EndExtConnections, null, Connection);
}

/// <summary>The numbers the format has for the code pages of imported text files.</summary>
static class CodePages
{
    /// <summary>The number of a code page in the ten bits the format has for it.</summary>
    public static int Number(string? page) => int.TryParse(page, NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : 1252;

    /// <summary>The code page of a number; null for the usual one.</summary>
    public static int? Page(int number) => number;
}
