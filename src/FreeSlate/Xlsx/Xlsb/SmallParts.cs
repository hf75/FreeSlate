using System.Globalization;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>The comments part ([MS-XLSB] 2.1.7.8) as the comments.xml Excel writes for it: authors, then each note with its text.</summary>
static class CommentsPart
{
    public static byte[] ToXml(byte[] part, IReadOnlyList<string> runFonts, Diagnostics diagnostics)
    {
        var xml = new Markup();
        xml.Start("comments").Attr("xmlns", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
            .Attr("xmlns:mc", "http://schemas.openxmlformats.org/markup-compatibility/2006").Attr("mc:Ignorable", "xr")
            .Attr("xmlns:xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision");
        var root = xml.Depth;
        var reader = new RecordReader(part);
        string? uid = null;
        while (reader.Read())
        {
            var data = reader.Data;
            switch (reader.Type)
            {
                case Brt.BeginComments:
                case Brt.EndComments:
                case Brt.ACBegin:
                case Brt.ACEnd:
                case Brt.FRTBegin:
                case Brt.FRTEnd:
                    break;
                case Brt.Uid:
                    {
                        var guid = new Guid(data.Bytes(16));
                        uid = guid == Guid.Empty ? null : WorkbookPart.GuidText(guid);
                        break;
                    }
                case Brt.BeginCommentAuthors:
                    xml.EndTo(root).Start("authors");
                    break;
                case Brt.CommentAuthor:
                    xml.TextElement("author", data.Text());
                    break;
                case Brt.EndCommentAuthors:
                case Brt.EndCommentList:
                    xml.EndTo(root);
                    break;
                case Brt.BeginCommentList:
                    xml.EndTo(root).Start("commentList");
                    break;
                case Brt.BeginComment:
                    {
                        var author = data.I32();
                        var reference = SheetPart.Rfx(ref data);
                        xml.EndTo(root + 1).Start("comment").Attr("ref", reference).Attr("authorId", author).Attr("shapeId", "0").Attr("xr:uid", uid);
                        uid = null;
                        break;
                    }
                case Brt.CommentText:
                    xml.Start("text");
                    StringsPart.RichText(xml, ref data, runFonts);
                    xml.End();
                    break;
                case Brt.EndComment:
                    xml.EndTo(root + 1);
                    break;
                default:
                    diagnostics.Skipped("comments", reader.Type);
                    break;
            }
        }
        return xml.ToArray();
    }
}

/// <summary>
/// The calculation chain part, a cache of the order Excel calculated the formulas in, as the calcChain.xml Excel writes
/// for it: each item a cell of a sheet (by the sheet's id), with whether it starts a new level or belongs to the chain
/// of the cell before.
/// </summary>
static class CalcChainPart
{
    const int Item = 63;

    public static byte[] ToXml(byte[] part)
    {
        var xml = new Markup();
        xml.Start("calcChain").Attr("xmlns", "http://schemas.openxmlformats.org/spreadsheetml/2006/main");
        var reader = new RecordReader(part);
        while (reader.Read())
        {
            if (reader.Type != Item)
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

/// <summary>
/// A table part ([MS-XLSB] 2.1.7.51) as the table.xml Excel writes for it: the table's range, names and formats, its
/// filter, its columns with their totals and formulas, its style.
/// </summary>
static class TablePart
{
    static readonly string[] Totals = ["none", "average", "count", "countNums", "max", "min", "sum", "stdDev", "var", "custom"];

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

    public static byte[] ToXml(byte[] part, SheetContext context)
    {
        var xml = new Markup();
        var reader = new RecordReader(part);
        string? uid = null;
        int firstRow = 0, firstColumn = 0, header = 1, column = 0;
        var root = 0;
        var depths = new Stack<int>();
        while (reader.Read())
        {
            var data = reader.Data;
            var type = reader.Type;
            switch (type)
            {
                case Brt.ACBegin:
                case Brt.ACEnd:
                case Brt.FRTBegin:
                case Brt.FRTEnd:
                    break;
                case Brt.Uid:
                    {
                        var guid = new Guid(data.Bytes(16));
                        uid = guid == Guid.Empty ? null : WorkbookPart.GuidText(guid);
                        break;
                    }
                case Brt.BeginList:
                    {
                        var (r1, r2, c1, c2) = (data.I32(), data.I32(), data.I32(), data.I32());
                        var kind = data.U32();
                        var id = data.U32();
                        header = (int)data.U32();
                        var totals = data.U32();
                        var flags = data.U32();
                        var dxfs = new uint[6];
                        for (var i = 0; i < dxfs.Length; i++)
                            dxfs[i] = data.U32();
                        var connection = data.U32();
                        var name = data.NullableText();
                        var display = data.NullableText();
                        var comment = data.NullableText();
                        var headerStyle = data.NullableText();
                        var dataStyle = data.NullableText();
                        var totalsStyle = data.NullableText();
                        (firstRow, firstColumn) = (r1, c1);
                        xml.Start("table").Attr("xmlns", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
                            .Attr("xmlns:mc", "http://schemas.openxmlformats.org/markup-compatibility/2006").Attr("mc:Ignorable", "xr xr3")
                            .Attr("xmlns:xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision")
                            .Attr("xmlns:xr3", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3")
                            .Attr("id", id).Attr("xr:uid", uid).Escaped("name", name).Escaped("displayName", display)
                            .Escaped("comment", string.IsNullOrEmpty(comment) ? null : comment).Attr("ref", WorkbookPart.Range(r1, c1, r2, c2));
                        if (kind == 2)
                            xml.Attr("tableType", "xml");
                        else if (kind == 3)
                            xml.Attr("tableType", "queryTable");
                        xml.Attr("headerRowCount", header, 1).Flag("insertRow", (flags & 4) != 0).Flag("insertRowShift", (flags & 8) != 0)
                            .Attr("totalsRowCount", totals, 0u).Flag("totalsRowShown", (flags & 1) != 0, true).Flag("published", (flags & 16) != 0);
                        Dxf(xml, "headerRowDxfId", dxfs[0]);
                        Dxf(xml, "dataDxfId", dxfs[1]);
                        Dxf(xml, "totalsRowDxfId", dxfs[2]);
                        Dxf(xml, "headerRowBorderDxfId", dxfs[4]);
                        Dxf(xml, "tableBorderDxfId", dxfs[3]);
                        Dxf(xml, "totalsRowBorderDxfId", dxfs[5]);
                        xml.Escaped("headerRowCellStyle", headerStyle).Escaped("dataCellStyle", dataStyle).Escaped("totalsRowCellStyle", totalsStyle);
                        if (connection != 0)
                            xml.Attr("connectionId", connection);
                        root = xml.Depth;
                        uid = null;
                        break;
                    }
                case Brt.BeginAFilter:
                    depths.Push(xml.Depth);
                    xml.Start("autoFilter").Attr("ref", SheetPart.Rfx(ref data)).Attr("xr:uid", uid);
                    uid = null;
                    break;
                case Brt.EndAFilter:
                case Brt.EndListCols:
                case Brt.EndSortState:
                case Brt.EndFilterColumn:
                case Brt.EndFilters:
                case Brt.EndCustomFilters:
                    if (depths.Count > 0)
                        xml.EndTo(depths.Pop());
                    break;
                case Brt.BeginListCols:
                    depths.Push(xml.Depth);
                    xml.Start("tableColumns").Attr("count", data.U32());
                    break;
                case Brt.BeginListCol:
                    {
                        var id = data.U32();
                        var total = data.I32();
                        var headerDxf = data.U32();
                        var dataDxf = data.U32();
                        var totalDxf = data.U32();
                        var field = data.U32();
                        var unique = data.NullableText();
                        var caption = data.NullableText();
                        var label = data.NullableText();
                        var headerStyle = data.NullableText();
                        var dataStyle = data.NullableText();
                        var totalStyle = data.NullableText();
                        xml.Start("tableColumn").Attr("id", id).Attr("xr3:uid", uid).Escaped("uniqueName", unique).Escaped("name", caption ?? "");
                        if (total > 0 && total < Totals.Length)
                            xml.Attr("totalsRowFunction", Totals[total]);
                        else if (label != null)
                            xml.Escaped("totalsRowLabel", label);
                        if (field != 0)
                            xml.Attr("queryTableFieldId", field);
                        Dxf(xml, "headerRowDxfId", headerDxf);
                        Dxf(xml, "dataDxfId", dataDxf);
                        Dxf(xml, "totalsRowDxfId", totalDxf);
                        xml.Escaped("headerRowCellStyle", headerStyle).Escaped("dataCellStyle", dataStyle).Escaped("totalsRowCellStyle", totalStyle);
                        uid = null;
                        break;
                    }
                case Brt.ListCCFmla:
                case Brt.ListTrFmla:
                    {
                        var flags = data.U8();
                        var text = SheetPart.Formula(ref data, context, firstRow + header, firstColumn + column, FormulaPlace.Cell);
                        xml.Raw("<" + (type == Brt.ListCCFmla ? "calculatedColumnFormula" : "totalsRowFormula") + ((flags & 2) != 0 ? " array=\"1\">" : ">")
                            + WorkbookPart.FormulaContent(text) + "</" + (type == Brt.ListCCFmla ? "calculatedColumnFormula" : "totalsRowFormula") + ">");
                        break;
                    }
                case Brt.EndListCol:
                    xml.EndTo(depths.Count > 0 ? depths.Peek() + 1 : root);
                    column++;
                    break;
                case Brt.TableStyleClient:
                    {
                        var flags = data.U16();
                        var name = data.NullableText();
                        xml.EndTo(root).Start("tableStyleInfo").Escaped("name", name).Attr("showFirstColumn", (flags & 1) != 0 ? "1" : "0")
                            .Attr("showLastColumn", (flags & 2) != 0 ? "1" : "0").Attr("showRowStripes", (flags & 4) != 0 ? "1" : "0")
                            .Attr("showColumnStripes", (flags & 8) != 0 ? "1" : "0").End();
                        break;
                    }
                case Brt.EndList:
                    xml.EndTo(root);
                    break;
                default:
                    context.Diagnostics.Skipped("table", type);
                    break;
            }
        }
        return xml.ToArray();
    }

    static void Dxf(Markup xml, string name, uint value)
    {
        if (value != uint.MaxValue)
            xml.Attr(name, value);
    }
}

/// <summary>
/// An external link part ([MS-XLSB] 2.1.7.25) as the externalLink.xml Excel writes for it: the workbook it links to, its
/// sheets and names, and the values of its cells the formulas use.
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

    public static byte[] ToXml(byte[] part, Book book, Diagnostics diagnostics)
    {
        var xml = new Markup();
        xml.Start("externalLink").Attr("xmlns", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
            .Attr("xmlns:mc", "http://schemas.openxmlformats.org/markup-compatibility/2006").Attr("mc:Ignorable", "x14 xxl21")
            .Attr("xmlns:x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main")
            .Attr("xmlns:xxl21", "http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021");
        var root = xml.Depth;
        var reader = new RecordReader(part);
        var sheets = new List<string>();
        var names = new List<string>();
        var book1 = -1;
        var dataSet = -1;
        var table = -1;
        var row = -1;
        while (reader.Read())
        {
            var data = reader.Data;
            switch (reader.Type)
            {
                case Brt.BeginSupBook:
                    {
                        var kind = data.U16();
                        var first = data.NullableText();
                        var second = data.Left >= 4 ? data.NullableText() : null;
                        if (kind == 0)
                        {
                            xml.Start("externalBook").Attr("xmlns:r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
                                .Attr("r:id", first);
                            book1 = xml.Depth;
                        }
                        else
                        {
                            // A DDE or OLE link: its service or class and its topic or document.
                            xml.Start(kind == 1 ? "ddeLink" : "oleLink");
                            if (kind == 1)
                                xml.Attr("xmlns:r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships").Escaped("ddeService", first).Escaped("ddeTopic", second);
                            else
                                xml.Attr("xmlns:r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships").Attr("r:id", first).Escaped("progId", second);
                        }
                        break;
                    }
                case Brt.SupTabs:
                    {
                        var count = data.Count(4);
                        xml.Start("sheetNames");
                        for (var i = 0; i < count; i++)
                        {
                            var name = data.Text();
                            sheets.Add(name);
                            xml.Start("sheetName").Escaped("val", name).End();
                        }
                        xml.End();
                        break;
                    }
                case Brt.SupNameStart:
                    names.Add(data.Text());
                    break;
                case Brt.SupNameBits:
                    break;
                case Brt.SupNameFmla:
                    break;
                case Brt.ExternTableStart:
                    {
                        if (dataSet < 0)
                        {
                            if (names.Count > 0)
                                WriteNames(xml, part, book, diagnostics);
                            dataSet = xml.Depth;
                            xml.Start("sheetDataSet");
                        }
                        xml.EndTo(dataSet + 1);
                        var index = data.U32();
                        var flags = data.U8();
                        table = xml.Depth;
                        xml.Start("sheetData").Attr("sheetId", index).Flag("refreshError", (flags & 1) != 0);
                        break;
                    }
                case Brt.ExternRowHdr:
                    if (table < 0)
                        break;
                    xml.EndTo(table + 1);
                    row = data.I32();
                    xml.Start("row").Attr("r", row + 1);
                    break;
                case Brt.ExternCellBlank:
                case Brt.ExternCellReal:
                case Brt.ExternCellBool:
                case Brt.ExternCellError:
                case Brt.ExternCellString:
                    {
                        if (row < 0)
                            break;
                        var column = data.I32();
                        xml.Start("cell").Attr("r", WorkbookPart.Range(row, column, row, column));
                        switch (reader.Type)
                        {
                            case Brt.ExternCellReal:
                                xml.Start("v").Text(SheetPart.Number(data.F64())).End();
                                break;
                            case Brt.ExternCellBool:
                                xml.Attr("t", "b").Start("v").Text(data.U8() != 0 ? "1" : "0").End();
                                break;
                            case Brt.ExternCellError:
                                xml.Attr("t", "e").Start("v").Text(FormulaReader.Error(data.U8())).End();
                                break;
                            case Brt.ExternCellString:
                                xml.Attr("t", "str").TextElement("v", data.Text());
                                break;
                        }
                        xml.End();
                        break;
                    }
                case Brt.ExternTableEnd:
                    if (table >= 0)
                        xml.EndTo(table);
                    table = row = -1;
                    break;
                case Brt.EndSupBook:
                    if (dataSet < 0 && names.Count > 0 && book1 >= 0)
                        WriteNames(xml, part, book, diagnostics);
                    xml.EndTo(root);
                    break;
                case Brt.ACBegin:
                case Brt.ACEnd:
                case Brt.FRTBegin:
                case Brt.FRTEnd:
                case Brt.SupNameEnd:
                    break;
                default:
                    diagnostics.Skipped("externalLink", reader.Type);
                    break;
            }
        }
        return xml.ToArray();
    }

    /// <summary>The defined names of the linked workbook, each with its formula and the sheet it belongs to.</summary>
    static void WriteNames(Markup xml, byte[] part, Book book, Diagnostics diagnostics)
    {
        xml.Start("definedNames");
        var reader = new RecordReader(part);
        string? name = null;
        var sheet = -1;
        string? formula = null;
        while (reader.Read())
        {
            var data = reader.Data;
            switch (reader.Type)
            {
                case Brt.SupNameStart:
                    Flush();
                    name = data.Text();
                    sheet = -1;
                    formula = null;
                    break;
                case Brt.SupNameBits:
                    if (data.Left >= 7)
                    {
                        var bits = data.Bytes(7);
                        sheet = BitConverter.ToInt32(bits[2..6]) - 1;
                    }
                    break;
                case Brt.SupNameFmla:
                    {
                        var cb = data.Count();
                        if (cb > 0)
                        {
                            var rgce = data.Bytes(cb);
                            try
                            {
                                formula = "=" + FormulaReader.Read(rgce, [], book, 0, 0, FormulaPlace.Name);
                            }
                            catch (InvalidDataException e)
                            {
                                diagnostics.Note("externalLink", e.Message);
                            }
                        }
                        break;
                    }
            }
        }
        Flush();
        xml.End();

        void Flush()
        {
            if (name == null)
                return;
            xml.Start("definedName").Escaped("name", name).Escaped("refersTo", formula);
            if (sheet >= 0)
                xml.Attr("sheetId", sheet);
            xml.End();
            name = null;
        }
    }

    internal static string Text(int value) => value.ToString(CultureInfo.InvariantCulture);
}

/// <summary>A chart sheet part ([MS-XLSB] 2.1.7.7) as the chartsheet.xml Excel writes for it: properties, views, protection, print settings, the drawing.</summary>
static class ChartsheetPart
{
    public static byte[] ToXml(byte[] part, Diagnostics diagnostics)
    {
        var xml = new Markup();
        xml.Start("chartsheet").Attr("xmlns", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
            .Attr("xmlns:r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
            .Attr("xmlns:mc", "http://schemas.openxmlformats.org/markup-compatibility/2006").Attr("mc:Ignorable", "xr xr3")
            .Attr("xmlns:xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision")
            .Attr("xmlns:xr3", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3");
        string? uid = null;
        var scan = new RecordReader(part);
        while (scan.Read())
        {
            if (scan.Type == Brt.Uid && scan.Length >= 16)
            {
                var guid = new Guid(scan.Data.Bytes(16));
                uid = guid == Guid.Empty ? null : WorkbookPart.GuidText(guid);
            }
        }
        xml.Attr("xr:uid", uid);
        var root = xml.Depth;
        var reader = new RecordReader(part);
        while (reader.Read())
        {
            var data = reader.Data;
            switch (reader.Type)
            {
                case Brt.BeginSheet:
                case Brt.EndSheet:
                case Brt.ACBegin:
                case Brt.ACEnd:
                case Brt.Uid:
                case Brt.FRTBegin:
                case Brt.FRTEnd:
                    break;
                case Brt.CsProp:
                    {
                        var flags = data.U16();
                        var color = data.Bytes(8).ToArray();
                        var codeName = data.Left >= 4 ? data.Text() : "";
                        var tab = !((color[0] >> 1) is 0 or 1 && color[1] == 64);
                        if (!tab && (flags & 1) != 0 && codeName.Length == 0)
                            break;
                        xml.Start("sheetPr").Flag("published", (flags & 1) != 0, true).Escaped("codeName", codeName.Length > 0 ? codeName : null);
                        if (tab)
                            StylesPart.Color(xml, "tabColor", color);
                        xml.End();
                        break;
                    }
                case Brt.BeginCsViews:
                    xml.EndTo(root).Start("sheetViews");
                    break;
                case Brt.BeginCsView:
                    {
                        var flags = data.U16();
                        var scale = data.U32();
                        var window = data.U32();
                        xml.Start("sheetView").Flag("tabSelected", (flags & 1) != 0).Attr("zoomScale", scale, 100u).Attr("workbookViewId", window)
                            .Flag("zoomToFit", (flags & 2) != 0).End();
                        break;
                    }
                case Brt.EndCsViews:
                    xml.EndTo(root);
                    break;
                case Brt.EndCsView:
                    break;
                case Brt.CsProtection:
                    {
                        var password = data.U16();
                        var locked = data.U32();
                        var objects = data.U32();
                        if (locked == 0 && password == 0)
                            break;
                        xml.Start("sheetProtection");
                        if (password != 0)
                            xml.Attr("password", password.ToString("X4", System.Globalization.CultureInfo.InvariantCulture));
                        xml.Flag("content", locked != 0).Flag("objects", objects == 0).End();
                        break;
                    }
                case Brt.Margins:
                    xml.Start("pageMargins").Attr("left", data.F64()).Attr("right", data.F64()).Attr("top", data.F64()).Attr("bottom", data.F64())
                        .Attr("header", data.F64()).Attr("footer", data.F64()).End();
                    break;
                case Brt.CsPageSetup:
                    {
                        var paper = data.U32();
                        var horizontal = data.U32();
                        var vertical = data.U32();
                        var copies = data.U32();
                        var first = data.I16();
                        var flags = data.U16();
                        var id = data.Left >= 4 ? data.NullableText() : null;
                        xml.Start("pageSetup").Attr("paperSize", paper, 1u).Attr("firstPageNumber", first, 1);
                        if ((flags & 8) == 0)
                            xml.Attr("orientation", (flags & 1) != 0 ? "landscape" : "portrait");
                        xml.Flag("blackAndWhite", (flags & 4) != 0).Flag("draft", (flags & 32) != 0).Flag("useFirstPageNumber", (flags & 16) != 0)
                            .Attr("horizontalDpi", horizontal, 600u).Attr("verticalDpi", vertical, 600u).Attr("copies", copies, 1u)
                            .Attr("r:id", string.IsNullOrEmpty(id) ? null : id).End();
                        break;
                    }
                case Brt.BeginHeaderFooter:
                    {
                        var flags = data.U16();
                        xml.Start("headerFooter").Flag("differentOddEven", (flags & 1) != 0).Flag("differentFirst", (flags & 2) != 0)
                            .Flag("scaleWithDoc", (flags & 4) != 0, true).Flag("alignWithMargins", (flags & 8) != 0, true);
                        foreach (var name in (string[])["oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"])
                        {
                            var text = data.Left >= 4 ? data.NullableText() : null;
                            if (!string.IsNullOrEmpty(text))
                                xml.TextElement(name, text);
                        }
                        xml.End();
                        break;
                    }
                case Brt.EndHeaderFooter:
                    break;
                case Brt.Drawing:
                    xml.Start("drawing").Attr("r:id", data.Text()).End();
                    break;
                case Brt.LegacyDrawing:
                    xml.Start("legacyDrawing").Attr("r:id", data.Text()).End();
                    break;
                case Brt.LegacyDrawingHF:
                    xml.Start("legacyDrawingHF").Attr("r:id", data.Text()).End();
                    break;
                case Brt.BkHim:
                    xml.Start("picture").Attr("r:id", data.Text()).End();
                    break;
                default:
                    diagnostics.Skipped("chartsheet", reader.Type);
                    break;
            }
        }
        return xml.ToArray();
    }
}
