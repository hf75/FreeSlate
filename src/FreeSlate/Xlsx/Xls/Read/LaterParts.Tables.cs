using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xls;

sealed partial class LaterParts
{
    readonly HashSet<int> tableNumbers = [];
    int tableParts;

    /// <summary>The number of a table in the workbook: its own where no other table has it.</summary>
    int TableNumber(int own)
    {
        var number = Math.Max(1, own);
        while (!tableNumbers.Add(number))
            number = tableNumbers.Max() + 1;
        return number;
    }

    /// <summary>The name of a style by its place among those of the file, as the package names it; null for none.</summary>
    string? StyleName(int place)
    {
        if ((uint)place >= (uint)book.Styles.Count)
            return null;
        var style = book.Styles[place];
        if (!style.BuiltIn || style.Name is { Length: > 0 })
            return Given(style.Name);
        return (string?)Styles.Element(Main + "cellStyles")?.Elements().FirstOrDefault(e => (string?)e.Attribute("builtinId") == Said(style.BuiltInId))?.Attribute("name") is { } name ? XString(name) : null;

        static string XString(string text) => Strings.XString.Decode(text);
    }

    /// <summary>The text a cell holds, one of the table of strings or its own.</summary>
    string TextOf(XlsCell cell) => cell.Text ?? ((uint)cell.Index < (uint)book.Strings.Count ? book.Strings[cell.Index].Text : "");

    // Tables: the lists of Excel 2003 and what later versions made of them ([MS-XLS] 2.4.111 to 2.4.113, 2.4.157).
    sealed partial class SheetRecords
    {
        /// <summary>The functions of a row of totals, by their numbers in the format.</summary>
        static readonly string?[] RowTotals = [null, "average", "count", "countNums", "max", "min", "sum", "stdDev", "var", "custom"];

        /// <summary>The kinds of data of XML schemas in the order of their numbers from 0x2101 on.</summary>
        static readonly string[] XmlKinds =
        [
            "anyType", "anyURI", "base64Binary", "boolean", "byte", "date", "dateTime", "gDay", "decimal", "double", "duration", "ENTITIES", "ENTITY", "float", "hexBinary", "ID", "IDREF",
            "IDREFS", "int", "integer", "language", "long", "gMonth", "gMonthDay", "Name", "NCName", "negativeInteger", "NMTOKEN", "NMTOKENS", "nonNegativeInteger", "nonPositiveInteger",
            "normalizedString", "NOTATION", "positiveInteger", "QName", "short", "string", "time", "token", "unsignedByte", "unsignedInt", "unsignedLong", "unsignedShort", "gYear", "gYearMonth",
        ];

        /// <summary>A table as it is read: its element, and what the records behind it add.</summary>
        sealed class TableRead
        {
            public required XElement Table;
            public required RangeRef Range;
            public required List<XElement> Columns;
            public XElement? Filter;

            /// <summary>Where its data come from: 0 the sheet, 1 a server, 2 XML, 3 a query.</summary>
            public int Source;

            /// <summary>The name of its part, once it has one.</summary>
            public string? Part;

            /// <summary>The columns that go on with one formula, by their places.</summary>
            public readonly List<int> Calculated = [];
        }

        readonly Dictionary<int, TableRead> tables = [];
        XElement? singleCells;

        static RangeRef Range8(BiffRecord record)
        {
            var (row1, row2, column1, column2) = (record.U16(), record.U16(), record.U16(), record.U16());
            return new RangeRef(row1, Math.Min(column1, (ushort)255), Math.Max(row1, row2), Math.Clamp(column2, column1, (ushort)255));
        }

        void Tables()
        {
            for (var i = 0; i < records.Count; i++)
            {
                var at = i;
                switch (records[i].Type)
                {
                    case Rt.Feature11 or Rt.Feature12:
                        Try(() => Table(records[at]));
                        break;
                    case Rt.List12:
                        Try(() => TableAddition(records[at]));
                        break;
                    case Rt.AutoFilter12:
                        Try(() => TableFilter(at));
                        break;
                    case Rt.SortData:
                        Try(() => TableSort(at));
                        break;
                }
            }
            if (singleCells != null)
                Add($"/xl/tables/tableSingleCells{index + 1}.xml", singleCells, "tableSingleCells", "tableSingleCells");
            if (tables.Count == 0)
                return;
            FromCells();
            var list = Element("tableParts", ("count", tables.Count));
            foreach (var table in tables.Values)
            {
                if (table.Filter is { } filter)
                    table.Table.AddFirst(filter);
                table.Part = $"/xl/tables/table{++owner.tableParts}.xml";
                list.Add(new XElement(Main + "tablePart", new XAttribute(Relations + "id", Add(table.Part, table.Table, "table", "table"))));
            }
            Put(list);
        }

        /// <summary>One table ([MS-XLS] 2.5.266 TableFeatureType).</summary>
        void Table(BiffRecord record)
        {
            record.Position = 12;
            if (record.U16() != 5)
                return;
            record.Skip(1 + 4);
            var areas = record.U16();
            record.Skip(4 + 2);
            if (areas == 0)
                return;
            var range = Range8(record);
            record.Skip(8 * (areas - 1));
            var start = record.Position;
            var (source, number, headers, totals) = (record.I32(), record.I32(), record.I32() != 0, record.I32() != 0);
            record.Skip(4);
            var size = record.I32();
            record.Skip(4);
            var flags = record.I32();
            if (size < 64 || size > record.Length - start)
                return;
            record.Position = start + size;
            var name = record.XLUnicodeString();
            var count = record.U16();
            // The provider of what the server's hash was made with; the number once more, as a text.
            if ((flags & 0x4000) != 0)
                record.XLUnicodeString();
            if ((flags & 0x10_0000) != 0)
                record.XLUnicodeString();
            var single = (flags & 0x200) != 0;
            if (count != range.Columns && !single)
                return;
            var table = Element("table", ("id", number), ("name", Given(name)), ("displayName", Given(name)), ("ref", range.ToString()),
                ("tableType", source switch { 2 => "xml", 3 => "queryTable", _ => null }), ("headerRowCount", headers ? null : 0), ("insertRow", Bit(flags, 8)), ("insertRowShift", Bit(flags, 0x10)),
                ("totalsRowCount", totals ? 1 : null), ("totalsRowShown", totals ? null : Bit(flags, 0x40, true)), ("published", Bit(flags, 0x100_0000)));
            var read = new TableRead { Table = table, Range = range, Columns = [], Source = source };
            if ((flags & 2) != 0 && headers && range.Rows > (totals ? 1 : 0))
                read.Filter = Element("autoFilter", ("ref", new RangeRef(range.Row, range.Column, range.LastRow - (totals ? 1 : 0), range.LastColumn).ToString()));
            for (var i = 0; i < count; i++)
                Column(record, read, i, headers, single);
            if (single)
            {
                if (read.Columns is [var cell] && cell.Element(Main + "xmlColumnPr") is { } mapping)
                    SingleCell(range, number, cell, mapping);
                return;
            }
            table.SetAttributeValue("id", owner.TableNumber(number));
            if (source == 2 && read.Columns.Select(c => c.Element(Main + "xmlColumnPr")).FirstOrDefault(m => m != null) is { } map && owner.ConnectionOf(map) is > 0 and var connection)
                table.SetAttributeValue("connectionId", Said(connection));
            table.Add(With(Element("tableColumns", ("count", count)), read.Columns));
            tables[number] = read;
        }

        /// <summary>A column of a table ([MS-XLS] 2.5.113 Feat11FieldDataItem).</summary>
        void Column(BiffRecord record, TableRead table, int place, bool headers, bool single)
        {
            var number = record.I32();
            record.Skip(4);
            var (kind, function, totalSize, totalStyle, flags, dataSize, dataStyle) = (record.I32(), record.I32(), record.I32(), record.I32(), record.I32(), record.I32(), record.I32());
            var source = record.XLUnicodeString();
            var name = single ? source : record.XLUnicodeString();
            var (total, data) = (FormatOf(record, totalSize), FormatOf(record, dataSize));
            var column = Element("tableColumn", ("id", number), ("uniqueName", source is "0" or "" || table.Source == 0 ? null : source), ("name", name),
                ("totalsRowFunction", (uint)function < (uint)RowTotals.Length ? RowTotals[function] : null));
            table.Columns.Add(column);
            XElement? later = null, formula = null;
            string? label = null, headerStyle = null;
            int? field = null, header = null;
            if ((flags & 1) != 0)
            {
                var size = record.I32();
                record.Skip(2);
                var end = record.Position + size;
                if (size < 0 || end > record.Length)
                    throw new InvalidDataException("A table's filter runs past its record.");
                if (table.Filter is { } filter && FilterColumn(size >= 24 ? record : null, place, (flags & 2) != 0) is { } condition)
                    filter.Add(condition);
                record.Position = end;
            }
            if ((flags & 4) != 0)
            {
                // What the column shows of an XML map: one entry with the map's number and the path of the element.
                for (var entries = record.U16(); entries > 0; entries--)
                {
                    record.Skip(4);
                    var map = record.I32();
                    later = Element("xmlColumnPr", ("mapId", map), ("xpath", record.XLUnicodeString()), ("xmlDataType", (uint)(kind - 0x2101) < (uint)XmlKinds.Length ? XmlKinds[kind - 0x2101] : "string"));
                }
            }
            if ((flags & 8) != 0)
                record.Skip(record.U16());
            if ((flags & 0x80) != 0)
            {
                // Constants of arrays stand behind the tokens; how long they are only reading them says.
                var tokens = record.Bytes(record.U16()).ToArray();
                var text = owner.Decoder.Text(new XlsFormula(tokens, record.Span[record.Position..].ToArray()), FormulaPlace.Name, index, table.Range.LastRow, table.Range.Column + place, out var constants);
                record.Skip(constants);
                if (text != null)
                    formula = With(Element("totalsRowFormula", ("array", Bit(flags, 0x100))), text);
            }
            if ((flags & 0x400) != 0)
                label = record.XLUnicodeString();
            if (table.Source == 1)
                SkipServer(record);
            if (table.Source == 3)
                field = record.I32();
            if (!headers && !single)
            {
                header = FormatOf(record, record.I32());
                if ((flags & 0x200) != 0)
                    headerStyle = record.XLUnicodeString();
            }
            foreach (var (attribute, value) in new (string, object?)[] { ("totalsRowLabel", Given(label)), ("queryTableFieldId", field), ("headerRowDxfId", header), ("dataDxfId", data), ("totalsRowDxfId", total),
                ("headerRowCellStyle", Given(headerStyle)), ("dataCellStyle", owner.StyleName(dataStyle)), ("totalsRowCellStyle", owner.StyleName(totalStyle)) })
            {
                if (value != null)
                    column.SetAttributeValue(attribute, Said(value));
            }
            if (formula != null)
                column.Add(formula);
            if (later != null)
                column.Add(later);
            if ((flags & 0x800) != 0)
                table.Calculated.Add(place);
        }

        /// <summary>
        /// What the file leaves to the cells: it only marks the columns that go on with one formula, and their first formula is the
        /// column's (measured: B3-B2 where the first cell of the data, C3, is empty and C4 has B4-B3); what a shown totals row says
        /// without a function is a label.
        /// </summary>
        void FromCells()
        {
            var formulas = new List<(RangeRef Cells, XElement Column)>();
            var labels = new Dictionary<(int Row, int Column), XElement>();
            foreach (var table in tables.Values)
            {
                var (range, totals) = (table.Range, table.Table.Attribute("totalsRowCount") != null);
                var first = range.Row + (table.Table.Attribute("headerRowCount") == null ? 1 : 0);
                var last = range.LastRow - (totals ? 1 : 0);
                foreach (var place in first <= last ? table.Calculated : [])
                    formulas.Add((new RangeRef(first, range.Column + place, last, range.Column + place), table.Columns[place]));
                for (var i = 0; totals && i < table.Columns.Count; i++)
                {
                    if (table.Columns[i].Attribute("totalsRowFunction") == null && table.Columns[i].Attribute("totalsRowLabel") == null)
                        labels[(range.LastRow, range.Column + i)] = table.Columns[i];
                }
            }
            if (formulas.Count + labels.Count == 0)
                return;
            var found = new Dictionary<XElement, XlsCell>();
            foreach (var cell in Sheet.Cells)
            {
                if (cell.Formula != null)
                {
                    foreach (var (cells, column) in formulas)
                    {
                        if (cells.Contains(cell.Row, cell.Column) && (!found.TryGetValue(column, out var before) || before.Row > cell.Row))
                            found[column] = cell;
                    }
                }
                else if (labels.Count > 0 && cell.Kind == XlsValue.Text && labels.TryGetValue((cell.Row, cell.Column), out var labelled) && Given(owner.TextOf(cell)) is { } label)
                    labelled.SetAttributeValue("totalsRowLabel", Said(label));
            }
            foreach (var (column, cell) in found)
            {
                if (FormulaOf(cell.Row, cell.Column, cell.Formula!) is not var (text, array))
                    continue;
                // As the first row of the data has it, whichever cell it is taken from.
                if (formulas.Find(f => f.Column == column).Cells.Row is var first && first != cell.Row)
                    text = FormulaWriter.Write(FormulaParser.Parse(text, cell.Row, cell.Column), first, cell.Column);
                column.AddFirst(With(Element("calculatedColumnFormula", ("array", array ? true : null)), text));
            }
        }
        /// <summary>The text of a cell's formula: its own, the shared one it uses or the array formula it begins; null for one that cannot be read.</summary>
        (string Text, bool Array)? FormulaOf(int row, int column, XlsCellFormula formula)
        {
            var (tokens, place, array) = (formula.Parsed, FormulaPlace.Cell, false);
            if (tokens.Tokens is [0x01, ..])
            {
                bool Within(XlsRangeFormula f) => row >= f.Row1 && row <= f.Row2 && column >= f.Column1 && column <= f.Column2;
                if (Sheet.ArrayFormulas.Find(Within) is { } whole)
                    (tokens, array) = (whole.Parsed, true);
                else if (Sheet.SharedFormulas.Find(Within) is { } shared)
                    (tokens, place) = (shared.Parsed, FormulaPlace.Shared);
                else
                    return null;
            }
            return owner.Decoder.Text(tokens, place, index, row, column) is { } text ? (text, array) : null;
        }

        /// <summary>The place of a differential format that stands in a record with its size before it; null for none.</summary>
        int? FormatOf(BiffRecord record, int size)
        {
            if (size < 0 || size > record.Remaining)
                throw new InvalidDataException("A table's format runs past its record.");
            return size > 0 && Format(record.Bytes(size)) is { } format ? owner.Differential(format) : null;
        }

        /// <summary>What a server says of a column of its list ([MS-XLS] 2.5.119 Feat11WSSListInfo), for which there is no place in a package.</summary>
        static void SkipServer(BiffRecord record)
        {
            record.Skip(8 + 4);
            var flags = record.U8();
            var kind = record.U8();
            record.Skip(2);
            if ((flags & 0x10) != 0)
            {
                switch (kind)
                {
                    case 1:
                        record.XLUnicodeString();
                        break;
                    case 2:
                        record.Skip(4);
                        break;
                    case 3:
                        record.Skip(8);
                        break;
                }
            }
            if ((flags & 0x40) != 0)
                record.XLUnicodeString();
            record.Skip(4);
        }

        /// <summary>What Excel 2007 adds to a table ([MS-XLS] 2.4.157 List12): formats of its parts, its style, its name for formulas and a comment.</summary>
        void TableAddition(BiffRecord record)
        {
            record.Position = 12;
            var (kind, number) = (record.U16(), record.I32());
            if (!tables.TryGetValue(number, out var read))
                return;
            var table = read.Table;
            switch (kind)
            {
                case 0:
                {
                    var (sizes, places) = (new int[6], new int[3]);
                    for (var i = 0; i < 3; i++)
                        (sizes[i], places[i]) = (record.I32(), record.I32());
                    for (var i = 3; i < 6; i++)
                        sizes[i] = record.I32();
                    var formats = Array.ConvertAll(sizes, s => FormatOf(record, s));
                    var names = new string?[3];
                    for (var i = 0; i < 3 && record.Remaining >= 3; i++)
                        names[i] = places[i] >= 0 ? record.XLUnicodeString() : null;
                    foreach (var (attribute, value) in new (string, object?)[] { ("headerRowDxfId", formats[0]), ("dataDxfId", formats[1]), ("totalsRowDxfId", formats[2]), ("headerRowBorderDxfId", formats[4]),
                        ("tableBorderDxfId", formats[3]), ("totalsRowBorderDxfId", formats[5]), ("headerRowCellStyle", Given(names[0])), ("dataCellStyle", Given(names[1])), ("totalsRowCellStyle", Given(names[2])) })
                    {
                        if (value != null)
                            table.SetAttributeValue(attribute, Said(value));
                    }
                    break;
                }
                case 1:
                {
                    var flags = record.U16();
                    table.Elements(Main + "tableStyleInfo").Remove();
                    table.Add(Element("tableStyleInfo", ("name", Given(record.XLUnicodeString())), ("showFirstColumn", (flags & 1) != 0), ("showLastColumn", (flags & 2) != 0),
                        ("showRowStripes", (flags & 4) != 0), ("showColumnStripes", (flags & 8) != 0)));
                    break;
                }
                case 2:
                {
                    var (name, comment) = (Given(record.XLUnicodeString()), Given(record.XLUnicodeString()));
                    if (name != null)
                        table.SetAttributeValue("displayName", Said(name));
                    // A comment stands behind the names.
                    if (comment != null)
                        table.ReplaceAttributes(table.Attributes().SelectMany(a => a.Name == "ref" ? [new XAttribute("comment", Said(comment)), a] : new[] { a }).ToList());
                    break;
                }
            }
        }

        /// <summary>A cell filled from XML by a map of its own ([ECMA-376] 18.5.2.2 singleXmlCell).</summary>
        void SingleCell(RangeRef range, int number, XElement column, XElement mapping)
        {
            mapping.Name = Main + "xmlPr";
            singleCells ??= Element("singleXmlCells");
            singleCells.Add(With(Element("singleXmlCell", ("id", owner.TableNumber(number)), ("r", new CellRef(range.Row, range.Column).ToString()), ("connectionId", owner.ConnectionOf(mapping))),
                With(Element("xmlCellPr", ("id", (string?)column.Attribute("id")), ("uniqueName", (string?)column.Attribute("name"))), new XElement(mapping))));
        }
    }
}
