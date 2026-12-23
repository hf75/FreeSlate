using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using static FreeSlate.Xlsx.Xls.PivotNumbers;

namespace FreeSlate.Xlsx.Xls;

sealed partial class LaterParts
{
    /// <summary>A field as a pivot table shows it.</summary>
    sealed class PivotFieldShown
    {
        /// <summary>The axes it is on (row 1, column 2, page 4, values 8), its totals, its marks ([MS-XLS] 2.4.315 SXVDEx), the data field its items are sorted by, the one they are ranked by, its number format.</summary>
        public int Axis, Totals, SortBy = -1, RankBy = -1, Format;
        public uint Marks;
        public string? Name, Caption;
        public readonly List<(int Kind, int Marks, int Item, string? Name)> Items = [];

        /// <summary>What later versions say of it, all of it off where they say nothing: its marks, how many items are ranked, what its items are sorted by, that it has no button to choose them.</summary>
        public int Looks, Ranked;
        public XElement? Scope;
        public bool Bare;
    }

    // The pivot tables of a sheet ([MS-XLS] 2.1.7.20.5, PIVOTVIEW): what Excel 97 knows of them, then what later versions added.
    sealed partial class SheetRecords
    {
        /// <summary>The pivot tables of the sheet with the data they show and the part of each that is selected.</summary>
        readonly List<(XElement Table, PivotRead Data, XElement? Selection)> pivotTables = [];

        /// <summary>Reads the pivot tables; the data they show get what stands with them of the connection.</summary>
        public void FindPivots()
        {
            for (var at = 0; at < records.Count; at++)
            {
                if (records[at].Type == Rt.SxView)
                    Try(() => PivotView(new RecordReader(records, at)));
            }
        }

        /// <summary>Adds the parts of the pivot tables whose data could be read.</summary>
        void PivotTables()
        {
            foreach (var (table, data, selection) in pivotTables)
            {
                if (data.Id == 0)
                    continue;
                table.SetAttributeValue("cacheId", data.Id);
                var name = SheetParts.Free(owner.package, "/xl/pivotTables/pivotTable", ".xml");
                var id = Add(name, table, "pivotTable", "pivotTable");
                SheetParts.Relate(owner.package, name, data.Part, Office + "/pivotCacheDefinition");
                if (selection == null || Root.Element(Main + "sheetViews")?.Element(Main + "sheetView") is not { } view)
                    continue;
                selection.SetAttributeValue(Relations + "id", id);
                LaterParts.Put(view, selection, ["pane", "selection", "pivotSelection", "extLst"]);
            }
            // The conditional formats of the sheet that follow a pivot table are known by their priority.
            var priorities = pivotTables.Where(p => p.Data.Id != 0).SelectMany(p => p.Table.Descendants(Main + "conditionalFormat")).Select(c => (string?)c.Attribute("priority")).ToHashSet();
            if (priorities.Count == 0)
                return;
            foreach (var format in Root.Elements(Main + "conditionalFormatting"))
            {
                if (format.Elements(Main + "cfRule").Any(r => priorities.Contains((string?)r.Attribute("priority"))))
                    format.SetAttributeValue("pivot", "1");
            }
        }

        void PivotView(RecordReader reader)
        {
            var view = reader.Take();
            var (row, lastRow, column, lastColumn) = (view.U16(), view.U16(), view.U16(), view.U16());
            var (headerRow, dataRow, dataColumn, cache) = (view.U16() - row, view.U16() - row, view.U16() - column, view.U16());
            view.Skip(2);
            var (dataAxis, dataPosition) = (view.U16(), view.I16());
            var (fieldCount, rowCount, columnCount, pageCount, valueCount, downCount, acrossCount) = (view.U16(), view.U16(), view.U16(), view.U16(), view.U16(), view.U16(), view.U16());
            var (marks, look, nameLength, captionLength) = (view.U16(), view.U16(), view.U16(), view.U16());
            var (name, caption) = (view.XLUnicodeStringNoCch(nameLength), view.XLUnicodeStringNoCch(captionLength));
            if (cache >= owner.pivots.Count)
                return;
            var data = owner.pivots[cache];
            var fields = new List<PivotFieldShown>();
            for (var f = 0; f < fieldCount; f++)
                fields.Add(PivotField(reader));
            var (rows, columns) = (PivotAxis(reader, rowCount, fieldCount), PivotAxis(reader, columnCount, fieldCount));
            var pages = Element("pageFields", ("count", pageCount));
            if (pageCount > 0 && reader.Take(Rt.SxPi) is { } chosen)
            {
                for (var i = 0; i < pageCount; i++)
                {
                    var (field, item) = (Among(chosen.U16(), fieldCount), chosen.U16());
                    chosen.Skip(2);
                    pages.Add(Element("pageField", ("fld", field), ("item", item == AllItems ? null : Among(item, fields[field].Items.Count)), ("hier", -1)));
                }
            }
            var values = Element("dataFields", ("count", valueCount));
            for (var i = 0; i < valueCount; i++)
                values.Add(PivotValueField(reader, fieldCount));
            var lines = new List<BiffRecord>();
            while (reader.Take(Rt.SxLi) is { } record)
                lines.Add(record);
            // Of two axes without lines the format has nothing, else a record for each.
            var down = PivotLines("rowItems", lines.Count > 0 && (lines.Count > 1 || downCount > 0) ? lines[0] : null, downCount, rows, fields, valueCount);
            var across = PivotLines("colItems", lines.Count > 1 ? lines[1] : downCount == 0 ? lines.ElementAtOrDefault(0) : null, acrossCount, columns, fields, valueCount);
            var place = Element("location", ("ref", new RangeRef(row, column, Math.Max(row, lastRow), Math.Max(column, lastColumn)).ToString()), ("firstHeaderRow", Math.Max(0, headerRow)), ("firstDataRow", Math.Max(0, dataRow)),
                ("firstDataCol", Math.Max(0, dataColumn)));

            // What the table looks like as a whole, a part of it that is selected, and the formats of parts of it.
            var texts = new string?[6];
            var (flags, selection, formats) = (0x4F_0000u, (XElement?)null, Element("formats"));
            if (reader.Take(Rt.SxEx) is { } more)
            {
                var formatCount = more.U16();
                var lengths = new int[6];
                for (var i = 0; i < 3; i++)
                    lengths[i] = more.U16();
                var selected = more.U16();
                place.SetAttributeValue("rowPageCount", more.U16() is > 0 and var down1 ? Said(down1) : null);
                place.SetAttributeValue("colPageCount", more.U16() is > 0 and var across1 ? Said(across1) : null);
                flags = more.U32();
                for (var i = 3; i < 6; i++)
                    lengths[i] = more.U16();
                for (var i = 0; i < 6; i++)
                    texts[i] = Maybe(more, lengths[i]);
                for (; selected > 0 && reader.Take(Rt.SxSelect) is { } part; selected--)
                    selection = PivotSelection(part, Area(reader));
                for (; formatCount > 0 && reader.Take(Rt.SxFormat) is { } format; formatCount--)
                    formats.Add(PivotFormat(format, reader));
            }
            var later = new PivotAdded(fields, data, reader);
            // Before Excel 2007 what a format has of collapsed levels were their subtotals (measured).
            if (later.Created < 3)
            {
                foreach (var area in formats.Descendants(Main + "pivotArea").Where(a => a.Attribute("labelOnly") == null))
                    area.SetAttributeValue("collapsedLevelsAreSubtotals", "1");
            }
            var table = Element("pivotTableDefinition", ("name", name), ("cacheId", 0), ("dataOnRows", dataAxis == 1 ? true : null), ("dataPosition", dataPosition >= 0 ? dataPosition : null), ("autoFormatId", Unless(look, 1)),
                ("applyNumberFormats", (marks & 0x10) != 0), ("applyBorderFormats", (marks & 0x80) != 0), ("applyFontFormats", (marks & 0x20) != 0), ("applyPatternFormats", (marks & 0x100) != 0),
                ("applyAlignmentFormats", (marks & 0x40) != 0), ("applyWidthHeightFormats", (marks & 0x200) != 0), ("dataCaption", caption), ("grandTotalCaption", Given(later.GrandTotal)), ("errorCaption", texts[0]),
                ("showError", Bit(flags, 0x20_0000)), ("missingCaption", texts[1]), ("showMissing", Bit(flags, 0x40_0000, true)), ("pageStyle", texts[3]), ("pivotTableStyle", texts[4]), ("vacatedStyle", texts[5]), ("tag", texts[2]),
                ("updatedVersion", Unless(later.Updated, 0)), ("minRefreshableVersion", Unless(later.Least, 0)), ("showItems", Bit(later.Marks, 1, true)), ("editData", Bit(later.Marks, 2)), ("disableFieldList", Bit(later.Marks, 4)),
                ("showCalcMbrs", Off(later.Marks, 0x10)), ("visualTotals", Off(later.Marks, 0x20)), ("showMultipleLabel", Bit(later.Marks, 0x40, true)),
                ("showDataDropDown", Off(later.Marks, 0x100)), ("showDrill", Off(later.Layout, 0x10_0000)), ("printDrill", Bit(later.Layout, 0x20_0000)),
                ("showMemberPropertyTips", Bit(later.Layout, 0x40_0000, true)), ("showDataTips", Off(later.Layout, 0x80_0000)), ("enableWizard", Bit(flags, 0x1_0000, true)), ("enableDrill", Bit(flags, 0x2_0000, true)),
                ("enableFieldProperties", Bit(flags, 0x4_0000, true)), ("preserveFormatting", Bit(flags, 0x8_0000, true)), ("useAutoFormatting", Bit(marks, 8)), ("pageWrap", Unless((int)(flags >> 1 & 0xFF), 0)), ("pageOverThenDown", Bit(flags, 1)),
                ("subtotalHiddenItems", Bit(flags, 0x80_0000)), ("rowGrandTotals", Bit(marks, 1, true)), ("colGrandTotals", Bit(marks, 2, true)), ("fieldPrintTitles", Bit(later.Printing, 2)), ("itemPrintTitles", Bit(later.Printing, 0x20)),
                ("mergeItem", Bit(flags, 0x10_0000)), ("createdVersion", Unless(later.Created, 0)), ("indent", Unless((int)(later.Layout >> 24 & 0x7F), 1)), ("showHeaders", Off(later.Layout, 0x8000_0000)),
                ("compact", Bit(later.Layout, 1, true)), ("outline", Bit(later.Layout, 2)), ("outlineData", Bit(later.Layout, 4)), ("compactData", Bit(later.Layout, 8, true)), ("published", Bit(later.Layout, 0x20)),
                ("gridDropZones", (later.Layout & 0x10) == 0 ? true : null), ("immersive", Off(later.Layout, 0x40)), ("multipleFieldFilters", Off(later.Layout, 0x80)),
                ("rowHeaderCaption", later.RowCaption), ("colHeaderCaption", later.ColumnCaption), ("fieldListSortAscending", Bit(later.Layout, 0x100)), ("customListSort", Off(later.Layout, 0x400)));
            table.Add(place, With(Element("pivotFields", ("count", fieldCount)), fields.Select((f, i) => PivotField(f, i, data, later)).ToArray<object>()));
            foreach (var part in new[] { AxisFields("rowFields", rows), down, AxisFields("colFields", columns), across, pages, values, Counted(formats), Counted(later.Conditions), later.Style, Counted(later.Filters) })
            {
                if (part is { HasElements: true } or { Name.LocalName: "pivotTableStyleInfo" })
                    table.Add(part);
            }
            // A cube's tables have records for its hierarchies, which are not read: they stay as the cells they show.
            if (later.Cube || data.Fields.Count != fieldCount)
                return;
            for (var f = 0; f < fieldCount; f++)
            {
                foreach (var item in fields[f].Items)
                    Among(item.Kind == 0 ? item.Item : 0, Math.Max(1, data.Fields[f].Items.Count));
            }
            pivotTables.Add((table, data, selection));
        }

        /// <summary>A place in a list the table or its data has; one behind its end is damage.</summary>
        static int Among(int place, int count) => (uint)place < (uint)count ? place : throw new InvalidDataException("A pivot table names what it does not have.");

        static XElement Counted(XElement list)
        {
            list.SetAttributeValue("count", list.Elements().Count());
            return list;
        }

        // --------------------------------------------------------------------------------------------------------
        // Fields

        /// <summary>A field of the table as Excel 97 has it ([MS-XLS] 2.4.314 Sxvd, 2.4.316 SXVI, 2.4.315 SXVDEx).</summary>
        static PivotFieldShown PivotField(RecordReader reader)
        {
            var record = reader.Take(Rt.SxVd) ?? throw new InvalidDataException("A field of a pivot table is missing.");
            var field = new PivotFieldShown { Axis = record.U16() };
            record.Skip(2);
            field.Totals = record.U16();
            var count = record.U16();
            field.Name = Maybe(record, record.U16());
            for (; count > 0 && reader.Take(Rt.SxVi) is { } item; count--)
            {
                var (kind, marks, place) = (item.U16(), item.U16(), (int)item.U16());
                field.Items.Add((kind, marks, place, Maybe(item, item.U16())));
            }
            if (reader.Take(Rt.SxVdEx) is { } more)
            {
                (field.Marks, field.SortBy, field.RankBy, field.Format) = (more.U32(), more.I16(), more.I16(), more.U16());
                if (more.Remaining >= 10)
                {
                    var length = more.U16();
                    more.Skip(8);
                    field.Caption = Maybe(more, length);
                }
            }
            return field;
        }

        /// <summary>The same with what later versions say of it.</summary>
        XElement PivotField(PivotFieldShown field, int index, PivotRead data, PivotAdded later)
        {
            var (marks, looks) = (field.Marks, field.Looks);
            // None is as many as usual (measured).
            var ranked = field.Ranked > 0 ? field.Ranked : marks >> 24 > 0 ? (int)(marks >> 24) : 10;
            var element = Element("pivotField", ("name", field.Name), ("axis", AxisOf(field.Axis & 7)), ("dataField", Bit(field.Axis, 8)), ("subtotalCaption", field.Caption), ("showDropDowns", field.Bare ? false : null),
                ("compact", Bit(looks, 8, true)), ("numFmtId", Unless(field.Format, 0)), ("outline", Bit(marks, 0x20_0000, true)), ("subtotalTop", Bit(marks, 0x80_0000, true)), ("dragToRow", Bit(marks, 2, true)),
                ("dragToCol", Bit(marks, 4, true)), ("dragToPage", Bit(marks, 8, true)), ("dragToData", Off(marks, 0x20)), ("dragOff", Bit(marks, 0x10, true)), ("showAll", Bit(marks, 1, true)),
                ("insertBlankRow", Bit(marks, 0x40_0000)), ("serverField", Bit(marks, 0x80)), ("insertPageBreak", Bit(marks, 0x4000)), ("autoShow", Bit(marks, 0x800)), ("topAutoShow", Bit(marks, 0x1000, true)),
                ("hideNewItems", Bit(marks, 0x8000)), ("measureFilter", later.Measured.Contains(index) ? true : null), ("includeNewItemsInFilter", (looks & 0x20) == 0 ? true : null),
                ("itemPageCount", Unless(ranked, 10)), ("sortType", (marks & 0x200) == 0 ? null : (marks & 0x400) != 0 ? "ascending" : "descending"),
                ("nonAutoSortDefault", Bit(looks, 0x10)), ("rankBy", field.RankBy >= 0 ? field.RankBy : null));
            for (var i = 0; i < Totals.Length; i++)
            {
                if ((field.Totals & 1 << i) != 0 != (i == 0))
                    element.SetAttributeValue(Totals[i] + "Subtotal", i == 0 ? "0" : "1");
            }
            if (field.Items.Count > 0)
            {
                element.Add(With(Element("items", ("count", field.Items.Count)), field.Items.Select(i => Element("item", ("n", i.Name), ("t", i.Kind == 0 ? null : Named(Totals, i.Kind - 1) ?? (i.Kind == 0xD ? "grand" : "blank")),
                    ("h", Bit(i.Marks, 1)), ("sd", Off(i.Marks, 2)), ("f", Bit(i.Marks, 8)), ("m", Bit(i.Marks, 0x10)), ("x", i.Kind == 0 && data.Fields.Count > index && data.Fields[index].Items.Count > 0 ? i.Item : null))).ToArray<object>()));
            }
            if (field.SortBy >= 0)
            {
                // Without an area of its own the items are sorted by the grand totals of the data field.
                var scope = field.Scope;
                if (scope == null)
                    Refer(scope = Area(0x10, -1, 0, null, lines: false), -2, false, 1, 1, BiffRecord.Over([(byte)field.SortBy, (byte)(field.SortBy >> 8)]));
                element.Add(With(Element("autoSortScope"), scope));
            }
            return element;
        }

        /// <summary>The fields of an axis: -2 for the place of several data fields.</summary>
        static int[] PivotAxis(RecordReader reader, int count, int fields)
        {
            if (count == 0)
                return [];
            var record = reader.Take(Rt.SxIvd) ?? throw new InvalidDataException("An axis of a pivot table is missing.");
            var axis = new int[count];
            for (var i = 0; i < count; i++)
                axis[i] = record.I16() is var field && field == -2 ? field : Among(field, fields);
            return axis;
        }

        static XElement? AxisFields(string name, int[] fields) => fields.Length == 0 ? null : With(Element(name, ("count", fields.Length)), fields.Select(f => Element("field", ("x", f))).ToArray<object>());

        /// <summary>The values a table shows ([MS-XLS] 2.4.278 SXDI).</summary>
        static XElement PivotValueField(RecordReader reader, int fields)
        {
            var record = reader.Take(Rt.SxDi) ?? throw new InvalidDataException("A data field of a pivot table is missing.");
            var (field, function, shown, baseField, baseItem, format) = (Among(record.U16(), fields), record.U16(), record.U16(), record.U16(), record.U16(), record.U16());
            return Element("dataField", ("name", Maybe(record, record.U16())), ("fld", field), ("subtotal", function == 0 ? null : Named(Functions, function)), ("showDataAs", shown == 0 ? null : Named(Shown, shown)),
                ("baseField", baseField < fields ? baseField : 0), ("baseItem", baseItem switch { Previous => 1_048_828, Next => 1_048_829, _ => baseItem }), ("numFmtId", Unless(format, 0)));
        }

        /// <summary>The lines of an axis: how much of each is as in the one before, its kind and its items ([MS-XLS] 2.5.259 SXLIItem).</summary>
        static XElement? PivotLines(string name, BiffRecord? record, int count, int[] axis, List<PivotFieldShown> fields, int values)
        {
            if (count == 0 || record == null)
                return null;
            var lines = Element(name, ("count", count));
            for (; count > 0; count--)
            {
                var (same, kind, items, marks) = (record.U16(), record.U16(), record.U16(), record.U16());
                var line = Element("i", ("t", kind == 0 ? null : Named(Lines, kind)), ("r", Unless(same, 0)), ("i", Unless(marks >> 1 & 0xFF, 0)));
                for (var i = 0; i < axis.Length; i++)
                {
                    var item = record.U16();
                    if (i >= same && i < items && item != NoItem)
                        line.Add(Element("x", ("v", Unless(Among(item, axis[i] < 0 ? values : fields[axis[i]].Items.Count), 0))));
                }
                lines.Add(line);
            }
            return lines;
        }

        // --------------------------------------------------------------------------------------------------------
        // Selections and formats

        static readonly string?[] PaneNames = ["bottomRight", "topRight", "bottomLeft"];

        /// <summary>The part of a pivot table that is selected ([MS-XLS] 2.4.302 SxSelect).</summary>
        XElement PivotSelection(BiffRecord record, XElement? area)
        {
            record.Skip(2);
            var pane = record.U8();
            record.Skip(1);
            // The only pane of a sheet is the last one here, and the first one in an .xlsx (measured).
            if (pane == 3 && !Root.Descendants(Main + "pane").Any())
                pane = 0;
            var (axis, dimension, start) = (record.U16(), record.U16(), record.U16());
            // The line the selection was made to last has no place in an .xlsx.
            record.Skip(2);
            var (min, max) = (record.U16(), record.U16());
            var (row, column, previousRow, previousColumn, marks) = (record.U16(), record.U16(), record.U16(), record.U16(), record.U16());
            return With(Element("pivotSelection", ("pane", Named(PaneNames!, pane)), ("showHeader", Bit(marks, 0x80)), ("label", Bit(marks, 0x20)), ("data", Bit(marks, 0x40)), ("extendable", Bit(marks, 0x200)),
                ("axis", AxisOf(axis)), ("dimension", Unless(dimension, 0)), ("start", Unless(start, 0)), ("min", Unless(min, 0)), ("max", Unless(max, 0)), ("activeRow", Unless(row, 0)), ("activeCol", Unless(column, 0)),
                ("previousRow", Unless(previousRow, 0)), ("previousCol", Unless(previousColumn, 0)), ("click", Unless(marks & 0x1F, 0))), area);
        }

        /// <summary>The format of a part of the table, or that it has none ([MS-XLS] 2.4.286 SxFormat).</summary>
        XElement PivotFormat(BiffRecord record, RecordReader reader)
        {
            var kind = record.U16() & 0xF;
            var area = Area(reader);
            var format = reader.Take(Rt.SxDxf) is { } look ? Format(look.Span) : null;
            return With(Element("format", ("action", kind == 0 ? "blank" : null), ("dxfId", format == null ? null : owner.Differential(format))), area);
        }
    }
}
