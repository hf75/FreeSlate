using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>The notes of a sheet ([MS-XLSB] 2.1.7.8) as the comments.xml Excel writes for them: the authors, then each note with its text. How they are written see <see cref="SmallRecords"/>.</summary>
static class CommentsPart
{
    static readonly Shape Author = new("author", Brt.CommentAuthor, 0, x =>
    {
        var name = x.Text(null);
        x.Later(markup => markup.Text(Strings.XString.Encode(name)));
    });

    static readonly Shape Note = new("comment", Brt.BeginComment, Brt.EndComment, x =>
    {
        var author = x.U32(null);
        x.Area("ref");
        x.Markup.Attr("authorId", author).Attr("shapeId", 0);
        x.Guid("guid");
        // A note without a text has no record of one.
        if (x.Reader!.Follows(Brt.EndComment))
            x.Later(markup => markup.Start("text").End());
    }, new Shape("text", Brt.CommentText, 0, x =>
    {
        var text = new Fields(x.Bytes(x.Left));
        StringsPart.RichText(x.Markup, ref text, x.Context.RunFonts);
    }))
    { Marked = 0x1102 };

    public static readonly Shape Root = new("comments", Brt.BeginComments, Brt.EndComments, null, new Shape("authors", Brt.BeginCommentAuthors, Brt.EndCommentAuthors, null, Author),
        new Shape("commentList", Brt.BeginCommentList, Brt.EndCommentList, null, Note))
    { Declares = "| xr" };
}

/// <summary>
/// The calculation chain part, a cache of the order Excel calculated the formulas in, as the calcChain.xml Excel writes
/// for it: each item a cell of a sheet (by the sheet's id), with whether it starts a new level or belongs to the chain
/// of the cell before.
/// </summary>
static class CalcChainPart
{
    public static byte[] ToXml(byte[] part)
    {
        var xml = new Markup();
        xml.Start("calcChain").Attr("xmlns", Exchange.Namespace("x"));
        var reader = new RecordReader(part);
        while (reader.Read())
        {
            if (reader.Type != Brt.CalcChainItem)
                continue;
            var data = reader.Data;
            var sheet = data.I32();
            var row = data.I32();
            var column = data.I32();
            var flags = data.Left > 0 ? data.U8() : 0;
            xml.Start("c").Attr("r", WorkbookPart.Range(row, column, row, column)).Attr("i", sheet).Flag("s", (flags & 1) != 0)
                .Flag("l", (flags & 2) != 0).Flag("t", (flags & 4) != 0).Flag("a", (flags & 8) != 0).End();
        }
        return xml.ToArray();
    }
}

/// <summary>What formulas name of a table ([MS-XLSB] 2.1.7.51); the rest of its part is read by <see cref="TableShapes.Table"/>.</summary>
static class TablePart
{
    /// <summary>The table's id, name and columns, which structured references name.</summary>
    public static void Gather(byte[] part, Book book)
    {
        var reader = new RecordReader(part);
        uint id = 0;
        string? name = null;
        var columns = new List<string>();
        while (reader.Read())
        {
            var data = reader.Data;
            switch (reader.Type)
            {
                case Brt.BeginList:
                    {
                        data.Skip(20);
                        id = data.U32();
                        data.Skip(4 + 4 + 4 + 24 + 4);
                        name = data.NullableText();
                        var display = data.NullableText();
                        name = display ?? name;
                        break;
                    }
                case Brt.BeginListCol:
                    {
                        data.Skip(24);
                        data.NullableText();
                        columns.Add(data.NullableText() ?? "");
                        break;
                    }
            }
        }
        if (name != null)
            book.Tables[id] = new TableShape(name, [.. columns]);
    }
}

/// <summary>
/// What is kept of another workbook, or of a program that gives data ([MS-XLSB] 2.1.7.25), as the externalLink.xml Excel
/// writes for it. How it is written see <see cref="SmallRecords"/>.
/// </summary>
static class ExternalLinkPart
{
    /// <summary>The sheets and names of the linked workbook, which the formulas that refer to it name.</summary>
    public static void Gather(byte[] part, SupportingLink link)
    {
        var reader = new RecordReader(part);
        while (reader.Read())
        {
            var data = reader.Data;
            switch (reader.Type)
            {
                case Brt.SupTabs:
                    {
                        var count = data.Count(4);
                        for (var i = 0; i < count; i++)
                            link.Sheets.Add(data.Text());
                        break;
                    }
                case Brt.SupNameStart:
                    link.Names.Add(new ExternalName(data.Text(), -1));
                    break;
                case Brt.SupNameBits:
                    {
                        // The sheet of the name before, if it belongs to one.
                        if (link.Names.Count > 0 && data.Left >= 7)
                        {
                            var bits = data.Bytes(7);
                            var sheet = BitConverter.ToInt32(bits[2..6]) - 1;
                            var last = link.Names[^1];
                            link.Names[^1] = last with { Sheet = sheet };
                        }
                        break;
                    }
            }
        }
    }

    static bool Kind(RecordReader reader, int kind) => reader.Length >= 2 && reader.Bytes[0] == kind;

    // ----------------------------------------------------------------------------------------------------------------
    // Another workbook

    /// <summary>What a name of another workbook stands for: a range of its sheets in one of four tokens, which have two bytes for a row and one for a column.</summary>
    static string? Range(ReadOnlySpan<byte> tokens, List<string> sheets)
    {
        if (tokens.IsEmpty)
            return null;
        var data = new Fields(tokens);
        var token = data.U8();
        if (token is not (0x3A or 0x3B))
            return "#REF!";
        var (first, last) = (data.U16(), data.U16());
        if (first >= sheets.Count || last >= sheets.Count)
            return "#REF!";
        var (row, bottom) = (data.U16(), 0);
        if (token == 0x3B)
            bottom = data.U16();
        var column = data.U16();
        var from = sheets[first] == sheets[last] ? sheets[first] : sheets[first] + ":" + sheets[last];
        return "'" + from.Replace("'", "''") + "'!" + Cell(row, column) + (token == 0x3B ? ":" + Cell(bottom, data.U16()) : "");

        static string Cell(int row, int column) =>
            ((column & 0x4000) != 0 ? "" : "$") + CellRef.ColumnName(column & 0xFF) + ((column & 0x8000) != 0 ? "" : "$") + (row + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
    }

    static readonly Shape Names = new("definedNames", 0, 0, null, new Shape("definedName", Brt.SupNameStart, Brt.SupNameEnd, x => x.Text("name"),
        new Shape("", Brt.SupNameFmla, 0, x =>
        {
            if (x.More(4) && x.I32(null) is > 0 and var size && Range(x.Bytes(size), x.Context.LinkSheets) is { } formula)
                x.Markup.Escaped("refersTo", formula.StartsWith('#') ? formula : "=" + formula);
        }),
        new Shape("", Brt.SupNameBits, 0, x =>
        {
            x.Skip(2);
            if (x.I32(null) is > 0 and var sheet)
                x.Markup.Attr("sheetId", sheet - 1);
        })));

    static readonly Shape Values = new("sheetDataSet", 0, 0, null, new Shape("sheetData", Brt.ExternTableStart, Brt.ExternTableEnd) { Reading = ReadValues });

    /// <summary>The values formulas used of a sheet, row by row.</summary>
    static void ReadValues(RecordReader reader, Markup xml, ExchangeContext context)
    {
        var start = reader.Data;
        var depth = xml.Depth;
        xml.Start("sheetData").Attr("sheetId", start.U32()).Flag("refreshError", (start.U8() & 1) != 0);
        var (row, metadata) = (-1, 0);
        while (reader.Read() && reader.Type != Brt.ExternTableEnd)
        {
            var data = reader.Data;
            switch (reader.Type)
            {
                case Brt.ExternRowHdr:
                    row = data.I32();
                    xml.EndTo(depth + 1).Start("row").Attr("r", row + 1);
                    break;
                case Brt.ExternValueMeta:
                    metadata = data.I32();
                    break;
                case Brt.ExternCellBlank or Brt.ExternCellReal or Brt.ExternCellBool or Brt.ExternCellError or Brt.ExternCellString when row >= 0:
                    xml.Start("cell").Attr("r", Exchange.Place(row, data.I32()).ToString());
                    var (type, value) = reader.Type switch
                    {
                        Brt.ExternCellReal => (null, Markup.Number(data.F64())),
                        Brt.ExternCellBool => ("b", data.U8() != 0 ? "1" : "0"),
                        Brt.ExternCellError => ("e", FormulaReader.Error(data.U8())),
                        Brt.ExternCellString => ("str", data.Text()),
                        _ => (null, null),
                    };
                    xml.Attr("t", type).Attr("vm", metadata, 0);
                    if (value != null)
                        xml.TextElement("v", value);
                    xml.End();
                    metadata = 0;
                    break;
                default:
                    context.Diagnostics.Skipped(context.Part, reader.Type);
                    break;
            }
        }
        xml.EndTo(depth);
    }

    static readonly Shape Workbook = new("externalBook", Brt.BeginSupBook, Brt.EndSupBook, x =>
    {
        x.Skip(2);
        x.Context.LinkSheets.Clear();
        x.Markup.Attr("xmlns:r", Exchange.Namespace("r"));
        x.NullableText("r:id");
    },
        new Shape("xxl21:alternateUrls", Brt.ExternalLinksAlternateUrls, 0, x =>
        {
            x.Text("driveId", "");
            x.Text("itemId", "");
            foreach (var kind in (ReadOnlySpan<string>)["xxl21:absoluteUrl", "xxl21:relativeUrl"])
            {
                var (element, id) = (kind, x.Text(null));
                if (id.Length > 0)
                    x.Later(markup => markup.Start(element).Escaped("r:id", id).End());
            }
        })
        { Alone = 0x1106 },
        new Shape("sheetNames", Brt.SupTabs, 0, x =>
        {
            var count = x.U32(null);
            for (var i = 0u; i < count && x.Left >= 4; i++)
            {
                var name = x.Text(null);
                x.Context.LinkSheets.Add(name);
                x.Later(markup => markup.Start("sheetName").Escaped("val", name).End());
            }
        }),
        Names, Values)
    { Meant = reader => Kind(reader, 0) };

    // ----------------------------------------------------------------------------------------------------------------
    // Programs that give data

    static Shape Value(int record, string? type, Func<Exchange, string> value) => new("value", record, 0, x =>
    {
        var text = value(x);
        x.Markup.Attr("t", type);
        x.Later(markup => markup.TextElement("val", text));
    });

    /// <summary>The names a program gives data by, each with how it is kept and what it was last.</summary>
    static Shape Items(string list, string item, string flags) => new(list, 0, 0, null, new Shape(item, Brt.SupNameStart, Brt.SupNameEnd, x => x.Text("name", "0"),
        new Shape("", Brt.SupNameFmla),
        new Shape("", Brt.SupNameBits, 0, x => x.Flags(7, flags)),
        new Shape("values", Brt.SupNameValueStart, Brt.SupNameValueEnd, x =>
        {
            x.I32("rows", 1);
            x.I32("cols", 1);
        }, Value(Brt.SupNameNum, null, x => Markup.Number(x.F64(null))), Value(Brt.SupNameSt, "str", x => x.Text(null)), Value(Brt.SupNameBool, "b", x => x.U8(null) != 0 ? "1" : "0"),
            Value(Brt.SupNameErr, "e", x => FormulaReader.Error(x.U8(null))), new Shape("value", Brt.SupNameNil, 0, x => x.Markup.Attr("t", "nil")))));

    static readonly Shape Dde = new("ddeLink", Brt.BeginSupBook, Brt.EndSupBook, x =>
    {
        x.Skip(2);
        x.Text("ddeService");
        x.Text("ddeTopic");
    }, Items("ddeItems", "ddeItem", "- advise preferPic ole -28 -24"))
    { Meant = reader => Kind(reader, 1) };

    static readonly Shape Ole = new("oleLink", Brt.BeginSupBook, Brt.EndSupBook, x =>
    {
        x.Skip(2);
        x.Markup.Attr("xmlns:r", Exchange.Namespace("r"));
        x.Text("r:id");
        x.Text("progId");
    }, Items("oleItems", "oleItem", "- advise preferPic -2 icon -26 -24"))
    { Meant = reader => Kind(reader, 2) };

    public static readonly Shape Root = new("externalLink", 0, 0, null, Workbook, Dde, Ole) { Declares = "| x14 xxl21" };
}
