using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // Tables: the lists of Excel 2003 (Feature11), those it does not know (Feature12), and what Excel 2007 added (List12).
    sealed partial class SheetRecords
    {
        /// <summary>The functions of a row of totals, by their numbers in the format.</summary>
        static readonly string[] RowTotals = ["none", "average", "count", "countNums", "max", "min", "sum", "stdDev", "var", "custom"];

        /// <summary>The tables of the sheet that lie on the sheet the format has.</summary>
        IEnumerable<(XElement Markup, RangeRef Range)> SheetTables()
        {
            foreach (var entry in Children(Section("tableParts"), "tablePart"))
            {
                if (sheet.Part != null && RelationshipId(entry) is { } id && sheet.Workbook.Package.Relationship(sheet.Part, id) is { External: false } relationship
                    && owner.Root(relationship.Target) is { } markup && RangeRef.TryParse(Text(markup, "ref") ?? "", out var range) && range.LastRow < BookWriter.Rows && range.LastColumn < BookWriter.Columns
                    && Children(Child(markup, "tableColumns"), "tableColumn").Count() == range.LastColumn - range.Column + 1)
                    yield return (markup, range);
            }
        }

        /// <summary>Where a table has its data from: the sheet (0), XML by a map (2), a connection (3).</summary>
        int SourceOf(XElement table) => Text(table, "tableType") switch { "xml" when owner.XmlMaps != null => 2, "queryTable" when QueryOf(table) != null => 3, _ => 0 };

        void Tables()
        {
            var first = true;
            void Head()
            {
                if (first)
                    Output.BeginFuture(Rt.FeatHdr11).U16(5).U8(1).U32(0xFFFFFFFF).U32(0xFFFFFFFF).I32(0).U16(0).End();
                first = false;
            }
            foreach (var (table, range) in SheetTables())
            {
                Head();
                TableRecords(table, range);
                Lost(CompatibilityProblem.Tables, CompatibilityLoss.OtherPrograms, range);
            }
            foreach (var (cell, range) in MappedCells())
            {
                Head();
                MappedCell(cell, range);
            }
        }

        /// <summary>One table ([MS-XLS] 2.5.266 TableFeatureType) with the records of later versions behind it, as Excel writes them.</summary>
        void TableRecords(XElement table, in RangeRef range)
        {
            var number = Whole(table, "id", 1) ?? 1;
            var headers = (Whole(table, "headerRowCount") ?? 1) != 0;
            var totals = (Whole(table, "totalsRowCount") ?? 0) != 0;
            var filter = Child(table, "autoFilter");
            var columns = Children(Child(table, "tableColumns"), "tableColumn").ToList();
            var later = !headers || columns.Exists(c => Text(c, "totalsRowLabel") is { Length: > 0 } || Child(c, "totalsRowFormula") != null && Text(c, "totalsRowFunction") == "custom");
            var source = SourceOf(table);
            // The tables of queries are no lists of Excel 2003 either, which had ranges for them.
            var type = later || source == 3 ? Rt.Feature12 : Rt.Feature11;
            // The header of a query's table does not say that it is about cells (measured).
            Output.Begin(type, Rt.ContinueFrt11).U16(type).U16(source == 3 ? 0 : 1);
            Ref8(Output, range);
            Output.U16(5).U8(0).U32(0).U16(1).U32(0).U16(0);
            Ref8(Output, range);
            var flags = (filter != null ? 6 : 0) | (Flag(table, "insertRow") ? 8 : 0) | (Flag(table, "insertRowShift") ? 0x10 : 0) | (Flag(table, "totalsRowShown", true) ? 0x40 : 0) | 0x00DF_0800
                | (Flag(table, "published") ? 0x0100_0000 : 0);
            Output.I32(source).I32(number).I32(headers ? 1 : 0).I32(totals ? 1 : 0).I32(0).I32(64).U16(0x77A1).U16(0).I32(flags).Zeros(16 + 16);
            Output.Text(Name(Text(table, "name") ?? Text(table, "displayName") ?? "")).U16(columns.Count);
            // The number once more, as a text.
            Output.Text(number.ToString(System.Globalization.CultureInfo.InvariantCulture));
            for (var i = 0; i < columns.Count; i++)
                TableColumn(columns[i], i, range, filter, headers, source);
            Output.End();
            TableFormats(table, number);
            // The filter ends before the row of totals.
            var filtered = totals && range.LastRow > range.Row ? new RangeRef(range.Row, range.Column, range.LastRow - 1, range.LastColumn) : range;
            foreach (var column in Children(filter, "filterColumn"))
            {
                if (Whole(column, "colId") is { } entry && entry < columns.Count && Read(column) is { Plain: false } conditions)
                    LaterFilter(column, entry, conditions, filtered, number, default);
            }
            var style = Child(table, "tableStyleInfo");
            Output.BeginFuture(Rt.List12).U16(1).I32(number);
            // A table the markup says no style of has stripes of rows (measured).
            Output.U16((Flag(style, "showFirstColumn") ? 1 : 0) | (Flag(style, "showLastColumn") ? 2 : 0) | (Flag(style, "showRowStripes", style == null) ? 4 : 0) | (Flag(style, "showColumnStripes") ? 8 : 0));
            Output.Text(Name(Text(style, "name") ?? "")).End();
            Output.BeginFuture(Rt.List12).U16(2).I32(number).Text(Name(Text(table, "displayName") ?? "")).Text(Cut(XString.Decode(Text(table, "comment") ?? ""), 32_767)).End();
            if (Child(table, "sortState") is { } sort)
                SortRecords(sort, SortOfTable, number, headers);
            if (Child(filter, "sortState") is { } order)
                SortRecords(order, SortOfFilter, number, headers);

            static string Name(string text) => Cut(XString.Decode(text), 255);
        }

        /// <summary>A column of a table ([MS-XLS] 2.5.113 Feat11FieldDataItem).</summary>
        void TableColumn(XElement column, int index, in RangeRef range, XElement? filter, bool headers, int source)
        {
            var filtered = Children(filter, "filterColumn").FirstOrDefault(f => Whole(f, "colId") == index);
            var function = Math.Max(0, Array.IndexOf(RowTotals, Text(column, "totalsRowFunction") ?? "none"));
            var formula = function == 9 && Child(column, "totalsRowFormula") is { } markup ? owner.Encode(markup.Value, TokenPlace.Name, Index, range.LastRow, range.Column + index) : null;
            var label = function == 0 && Text(column, "totalsRowLabel") is { Length: > 0 } given ? Cut(XString.Decode(given), 32_767) : null;
            var (total, data) = (Format(Text(column, "totalsRowDxfId")), Format(Text(column, "dataDxfId")));
            var style = headers ? null : Text(column, "headerRowCellStyle");
            var mapping = source == 2 ? Child(column, "xmlColumnPr") : null;
            int Style(string which) => Text(column, which) is { } name ? owner.styles.StyleIndex(XString.Decode(name)) : -1;
            Output.I32(Whole(column, "id", 1) ?? index + 1).I32(0).I32(mapping != null ? XmlKind(mapping) : 0).I32(function).I32(total.Length).I32(Style("totalsRowCellStyle"));
            Output.I32((filter != null ? 1 : 0) | (Flag(filtered, "hiddenButton") || !Flag(filtered, "showButton", true) ? 2 : 0) | (mapping != null ? 4 : 0) | (formula != null ? 0x80 : 0)
                | (formula != null && Flag(Child(column, "totalsRowFormula"), "array") ? 0x100 : 0) | (style != null ? 0x200 : 0) | (label != null ? 0x400 : 0) | (Child(column, "calculatedColumnFormula") != null ? 0x800 : 0));
            Output.I32(data.Length).I32(Style("dataCellStyle")).Text(Cut(XString.Decode(Text(column, "uniqueName") ?? "0"), 255)).Text(Cut(XString.Decode(Text(column, "name") ?? ""), 255));
            Output.Bytes(total).Bytes(data);
            if (filter != null)
            {
                var conditions = new BiffWriter();
                // The place of the column is not told here; what only later versions know leaves a condition of nothing.
                var kept = Read(filtered);
                if (kept is { Plain: true } simple)
                    OldFilter(conditions, 0, simple);
                else if (kept != null)
                    conditions.Zeros(5).U8(2).Zeros(18);
                Output.I32(conditions.Length).U16(0xFFFF).Bytes(conditions.Written);
            }
            if (mapping != null)
                Mapped(mapping, false);
            if (formula is { } tokens)
                Output.U16(tokens.Parsed.Length).Bytes(tokens.Parsed).Bytes(tokens.Extra);
            if (label != null)
                Output.Text(label);
            if (source == 3)
                Output.I32(Whole(column, "queryTableFieldId", 1) ?? index + 1);
            if (!headers)
            {
                var format = Format(Text(column, "headerRowDxfId"));
                Output.I32(format.Length).Bytes(format);
                if (style != null)
                    Output.Text(Cut(XString.Decode(style), 255));
            }
        }

        /// <summary>A differential format of the workbook as tables hold it; nothing for none.</summary>
        byte[] Format(string? number)
        {
            if (!int.TryParse(number, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var at) || Differential(at) is not { } markup)
                return [];
            var output = new BiffWriter();
            new DifferentialFormat(markup, owner.styles).Write(output, counted: false);
            var bytes = output.ToArray();
            // Whether its edges are those of all the cells together, not of each: the markup says only where they are not.
            if (Text(Child(markup, "border"), "outline") is not ("0" or "false"))
                bytes[4] |= 4;
            return bytes;
        }

        /// <summary>The formats new rows and columns of a table get, by its parts ([MS-XLS] 2.5.174 List12BlockLevel).</summary>
        void TableFormats(XElement table, int number)
        {
            var (header, data, total) = (Format(Text(table, "headerRowDxfId")), Format(Text(table, "dataDxfId")), Format(Text(table, "totalsRowDxfId")));
            var (border, headerBorder, totalBorder) = (Format(Text(table, "tableBorderDxfId")), Format(Text(table, "headerRowBorderDxfId")), Format(Text(table, "totalsRowBorderDxfId")));
            var styles = new[] { "headerRowCellStyle", "dataCellStyle", "totalsRowCellStyle" }.Select(n => Text(table, n) is { } name ? (Name: XString.Decode(name), Index: owner.styles.StyleIndex(XString.Decode(name))) : (Name: "", Index: -1)).ToArray();
            Output.BeginFuture(Rt.List12).U16(0).I32(number);
            Output.I32(header.Length).I32(styles[0].Index).I32(data.Length).I32(styles[1].Index).I32(total.Length).I32(styles[2].Index);
            Output.I32(border.Length).I32(headerBorder.Length).I32(totalBorder.Length);
            Output.Bytes(header).Bytes(data).Bytes(total).Bytes(border).Bytes(headerBorder).Bytes(totalBorder);
            foreach (var (name, index) in styles)
            {
                if (index >= 0)
                    Output.Text(Cut(name, 255));
            }
            Output.End();
        }
    }
}
