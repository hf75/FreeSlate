using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Styles;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    /// <summary>The kinds of totals in the order a field's marks count them ([MS-XLS] 2.4.314 Sxvd), after which its items are typed, too; the first is the one the data's own function gives.</summary>
    static readonly string[] PivotTotals = ["default", "sum", "countA", "avg", "max", "min", "product", "count", "stdDev", "stdDevP", "var", "varP"];

    // The pivot tables of a sheet ([MS-XLS] 2.1.7.20.5, PIVOTVIEW): what Excel 97 knows of them, then what later versions added.
    sealed partial class SheetRecords
    {
        /// <summary>The place an item takes that is none: all items of a page, an empty place in a line.</summary>
        const int AllItems = 0x7FFD, NoItem = 0x7FFF;

        /// <summary>The kinds of the lines of a pivot table, by their number ([MS-XLS] 2.5.259 SXLIItem).</summary>
        static readonly string[] Lines = ["data", "default", "sum", "countA", "count", "avg", "max", "min", "product", "stdDev", "stdDevP", "var", "varP", "grand", "blank"];

        /// <summary>How data are shown, by number ([MS-XLS] 2.4.278 SXDI).</summary>
        static readonly string[] Shown = ["normal", "difference", "percent", "percentDiff", "runTotal", "percentOfRow", "percentOfCol", "percentOfTotal", "index"];

        /// <summary>The functions data are put together by, by number.</summary>
        static readonly string[] Functions = ["sum", "count", "average", "max", "min", "product", "countNums", "stdDev", "stdDevp", "var", "varp"];

        /// <summary>The kinds of areas of a pivot table, by number.</summary>
        static readonly string[] Areas = ["none", "normal", "data", "all", "origin", "button", "topRight"];

        /// <summary>The number of an area's kind; the standard calls topEnd what Excel writes as topRight.</summary>
        internal static int AreaKind(string? kind) => kind == "topEnd" ? 6 : Math.Max(0, Array.IndexOf(Areas, kind ?? "normal"));

        void Pivots()
        {
            if (sheet.Part == null)
                return;
            foreach (var relationship in sheet.Workbook.Package.Relationships(sheet.Part))
            {
                if (!relationship.External && relationship.Type.EndsWith("/pivotTable", StringComparison.Ordinal) && owner.Root(relationship.Target) is { } table)
                    PivotView(table, Children(View(0), "pivotSelection").FirstOrDefault(s => RelationshipId(s) == relationship.Id));
            }
        }

        void PivotView(XElement table, XElement? selection)
        {
            var location = Child(table, "location");
            var cache = owner.Pivots.FindIndex(p => p.Id == Whole(table, "cacheId"));
            var fields = Children(Child(table, "pivotFields"), "pivotField").ToList();
            if (!RangeRef.TryParse(Text(location, "ref") ?? "", out var cells) || Within(cells) != cells || cache < 0 || fields.Count != owner.Pivots[cache].Fields.Count)
            {
                Lost(CompatibilityProblem.PivotTables, CompatibilityLoss.Content, cells);
                return;
            }
            var data = owner.Pivots[cache];
            var ranked = table.Descendants().Count(e => e.Name.LocalName == "dataField" && e.Attribute("pivotShowAs") != null);
            if (ranked > 0)
                Lost(CompatibilityProblem.PivotCalculations, CompatibilityLoss.Content, cells, ranked);
            // The fields of an axis, -2 for the place of several data fields.
            int[] Axis(string list, string item, string field) => [.. Children(Child(table, list), item).Select(f => Whole(f, field, -2, fields.Count - 1) ?? 0)];
            var (rows, columns) = (Axis("rowFields", "field", "x"), Axis("colFields", "field", "x"));
            JoinItems(table, data, fields, rows, columns);
            var pages = Children(Child(table, "pageFields"), "pageField").ToList();
            var values = Children(Child(table, "dataFields"), "dataField").ToList();
            var (down, across) = (Children(Child(table, "rowItems"), "i").ToList(), Children(Child(table, "colItems"), "i").ToList());
            var onRows = Flag(table, "dataOnRows");
            var name = PivotName(Text(table, "name"));
            var caption = PivotName(Text(table, "dataCaption"));
            var format = Whole(table, "autoFormatId", 0, 0xFFFF) ?? 1;
            Output.Begin(Rt.SxView).U16(cells.Row).U16(cells.LastRow).U16(cells.Column).U16(cells.LastColumn);
            Output.U16(cells.Row + (Whole(location, "firstHeaderRow", 0, 255) ?? 0)).U16(cells.Row + (Whole(location, "firstDataRow", 0, 255) ?? 0)).U16(cells.Column + (Whole(location, "firstDataCol", 0, 255) ?? 0));
            Output.U16(cache).U16(0).U16(onRows ? 1 : 2).U16(Whole(table, "dataPosition", 0, 0x7FFF) ?? -1);
            Output.U16(fields.Count).U16(rows.Length).U16(columns.Length).U16(pages.Count).U16(values.Count).U16(down.Count).U16(across.Count);
            Output.U16(Marks(table, ("rowGrandTotals", 1, true), ("colGrandTotals", 2, true), ("useAutoFormatting", 8, false), ("applyNumberFormats", 0x10, false), ("applyFontFormats", 0x20, false),
                ("applyAlignmentFormats", 0x40, false), ("applyBorderFormats", 0x80, false), ("applyPatternFormats", 0x100, false), ("applyWidthHeightFormats", 0x200, false)));
            Output.U16(format).U16(name.Length).U16(caption.Length).Uncounted(name).Uncounted(caption).End();
            for (var i = 0; i < fields.Count; i++)
                PivotField(fields[i], data, i);
            Places(rows);
            Places(columns);
            if (pages.Count > 0)
            {
                Output.Begin(Rt.SxPi);
                foreach (var page in pages)
                    Output.U16(Whole(page, "fld", 0, fields.Count - 1) ?? 0).U16(Whole(page, "item", 0, 0x7EF4) ?? AllItems).U16(PageButton());
                Output.End();
            }
            foreach (var value in values)
                PivotValueField(value, fields.Count);
            if (down.Count + across.Count > 0)
            {
                LineItems(down, rows, onRows && values.Count > 1, values.Count);
                LineItems(across, columns, !onRows && values.Count > 1, values.Count);
            }
            PivotLook(table, location, data, fields, rows, columns, selection);
            // A pivot table's tag (1), unlike that of a query's range, which the same record is for.
            Output.Begin(Rt.QsiSxTag).U16(Rt.QsiSxTag).U16(0).U16(1).U16(2).U32(0).U8(Whole(table, "updatedVersion", 0, 255) ?? 0).U8(Whole(table, "minRefreshableVersion", 0, 255) ?? 0).U16(0x10).Text(name).U16(0).End();
            if (data.Kind == 2)
                owner.QueryExtension(Output, owner.Connection(Whole(data.Source, "connectionId"), null, cache + 1));
            // Whether an older version loses something of the look (2: nested labels, stripes of columns), and whether the
            // labels of the first field of the rows stand on lines of their own (4), both as measured.
            bool Nested(int field) => field >= 0 && Flag(fields[field], "outline", true);
            var later = Flag(table, "outline") || rows.Concat(columns).Any(Nested) || Flag(Child(table, "pivotTableStyleInfo"), "showColStripes");
            Output.Begin(Rt.SxViewEx9).U16(Rt.SxViewEx9).U16(later ? 2 : 0).U32(0);
            Output.U32((uint)(Marks(table, ("fieldPrintTitles", 2, false), ("itemPrintTitles", 0x20, false)) | (rows.Any(r => r >= 0) && Nested(rows.First(r => r >= 0)) ? 4 : 0)));
            Output.U16(format).Text(PivotName(Text(table, "grandTotalCaption"))).End();
            PivotAdditions(table, name, data, fields, rows, columns, values.Count);
        }

        /// <summary>
        /// Takes out of a pivot table the items its data has joined with others (see <see cref="PivotData"/>), and lets what
        /// names items by their places name the ones that are left.
        /// </summary>
        static void JoinItems(XElement table, PivotData data, List<XElement> fields, int[] rows, int[] columns)
        {
            var places = new Dictionary<int, int[]>();
            for (var f = 0; f < fields.Count; f++)
            {
                if (data.Moved(f) is not { } moved)
                    continue;
                var items = Children(Child(fields[f], "items"), "item").ToList();
                var place = new int[items.Count];
                var seen = new Dictionary<int, int>();
                var next = 0;
                for (var i = 0; i < place.Length; i++)
                {
                    if (Whole(items[i], "x") is { } item && item < moved.Length)
                    {
                        if (seen.TryGetValue(moved[item], out var first))
                        {
                            place[i] = first;
                            items[i].Remove();
                            continue;
                        }
                        seen.Add(moved[item], next);
                        items[i].SetAttributeValue("x", moved[item]);
                    }
                    place[i] = next++;
                }
                places.Add(f, place);
            }
            if (places.Count == 0)
                return;
            void Move(XElement? element, string attribute, int field)
            {
                if (places.TryGetValue(field, out var place) && Whole(element, attribute) is { } at && at < place.Length)
                    element!.SetAttributeValue(attribute, place[at]);
            }
            foreach (var (list, axis) in new[] { ("rowItems", rows), ("colItems", columns) })
            {
                foreach (var line in Children(Child(table, list), "i"))
                {
                    var at = Whole(line, "r") ?? 0;
                    foreach (var item in Children(line, "x"))
                        Move(item, "v", at < axis.Length ? axis[at++] : -1);
                }
            }
            foreach (var page in Children(Child(table, "pageFields"), "pageField"))
                Move(page, "item", Whole(page, "fld") ?? -1);
            foreach (var value in Children(Child(table, "dataFields"), "dataField"))
                Move(value, "baseItem", Whole(value, "baseField") ?? -1);
            foreach (var reference in table.Descendants().Where(e => e.Name.LocalName == "reference"))
            {
                foreach (var item in Children(reference, "x"))
                    Move(item, "v", ReferenceField(reference));
            }
        }

        /// <summary>The number of the button a page's items are chosen by, among the objects of the sheet.</summary>
        int PageButton() => ++pageButtons;

        int pageButtons;

        /// <summary>The bits of what is set.</summary>
        internal static int Marks(XElement? element, params ReadOnlySpan<(string Name, int Bit, bool Usual)> marks)
        {
            var bits = 0;
            foreach (var (name, bit, usual) in marks)
                bits |= Flag(element, name, usual) ? bit : 0;
            return bits;
        }

        void Places(int[] fields)
        {
            if (fields.Length == 0)
                return;
            Output.Begin(Rt.SxIvd);
            foreach (var field in fields)
                Output.U16(field);
            Output.End();
        }

        /// <summary>A text that may be missing: its length, 0xFFFF for none.</summary>
        static string? Maybe(string? text, int most) => text == null ? null : Cut(XString.Decode(text), most);

        void MaybeText(string? text)
        {
            Output.U16(text?.Length ?? 0xFFFF);
            if (text != null)
                Output.Uncounted(text);
        }

        /// <summary>A field: the axis it is on, its totals, its items, how they are sorted and laid out.</summary>
        void PivotField(XElement field, PivotData data, int index)
        {
            var totals = 0;
            for (var i = 0; i < PivotTotals.Length; i++)
                totals |= Flag(field, PivotTotals[i] + "Subtotal", i == 0) ? 1 << i : 0;
            var items = Children(Child(field, "items"), "item").ToList();
            var axis = PivotAxis(Text(field, "axis")) | (Flag(field, "dataField") ? 8 : 0);
            Output.Begin(Rt.SxVd).U16(axis).U16(System.Numerics.BitOperations.PopCount((uint)totals)).U16(totals).U16(items.Count);
            MaybeText(Maybe(Text(field, "name"), 254));
            Output.End();
            foreach (var item in items)
            {
                var kind = Math.Max(0, Array.IndexOf(PivotTotals, Text(item, "t") ?? "data") + 1);
                Output.Begin(Rt.SxVi).U16(kind).U16((Flag(item, "h") ? 1 : 0) | (Flag(item, "sd", true) ? 0 : 2) | (Flag(item, "f") ? 8 : 0) | (Flag(item, "m") ? 0x10 : 0));
                Output.U16(kind == 0 ? Whole(item, "x", 0, 0x7EF4) ?? 0 : -1);
                MaybeText(Maybe(Text(item, "n"), 254));
                Output.End();
            }
            var (sort, _) = AutoSort(field);
            var flags = Marks(field, ("showAll", 1, true), ("dragToRow", 2, true), ("dragToCol", 4, true), ("dragToPage", 8, true), ("dragOff", 0x10, true), ("serverField", 0x80, false),
                ("autoShow", 0x800, false), ("topAutoShow", 0x1000, true), ("insertPageBreak", 0x4000, false), ("hideNewItems", 0x8000, false),
                ("outline", 0x20_0000, true), ("insertBlankRow", 0x40_0000, false), ("subtotalTop", 0x80_0000, true));
            flags |= Flag(field, "dragToData", true) ? 0 : 0x20;
            flags |= Text(field, "sortType") switch { "ascending" => 0x600, "descending" => 0x200, _ => 0 };
            flags |= data.Fields[index].Attribute("formula") != null ? 0x2000 : 0;
            Output.Begin(Rt.SxVdEx).U32((uint)flags | (uint)(Whole(field, "itemPageCount", 1, 255) ?? 10) << 24);
            Output.U16(sort).U16(Whole(field, "rankBy", 0, 0x7FFF) ?? -1).U16(owner.styles.NumberFormat(Whole(field, "numFmtId") ?? 0));
            // The caption of its totals has its length and eight empty bytes before it.
            var caption = Maybe(Text(field, "subtotalCaption"), 255);
            Output.U16(caption?.Length ?? 0xFFFF).Zeros(8);
            if (caption != null)
                Output.Uncounted(caption);
            Output.End();
        }

        internal static int PivotAxis(string? axis) => axis switch { "axisRow" => 1, "axisCol" => 2, "axisPage" => 4, "axisValues" => 8, _ => 0 };

        /// <summary>
        /// The data field a field's items are sorted by (-1 for their own values), and the area whose data that are; null
        /// where they are the grand totals, which needs no more to say.
        /// </summary>
        static (int Data, XElement? Area) AutoSort(XElement field)
        {
            if (Child(Child(field, "autoSortScope"), "pivotArea") is not { } area)
                return (-1, null);
            var references = Children(Child(area, "references"), "reference").ToList();
            var by = references.Find(r => ReferenceField(r) == -2);
            return (Whole(Child(by, "x"), "v", 0, 0x7FFF) ?? 0, references.Count > (by == null ? 0 : 1) ? area : null);
        }

        /// <summary>The field a reference of an area is to; -2, written as the largest numbers, for the data fields.</summary>
        internal static int ReferenceField(XElement reference) => Number(reference, "field") is { } field ? field >= 0x8000_0000 ? -2 : (int)Math.Min(field, 0x1FF) : -1;

        void PivotValueField(XElement value, int fields)
        {
            Output.Begin(Rt.SxDi).U16(Whole(value, "fld", 0, fields - 1) ?? 0).U16(Math.Max(0, Array.IndexOf(Functions, Text(value, "subtotal") ?? "sum")));
            // What the format has no number for (ranks, shares of a parent) the .xlsx has in an extension, too. In .xls the
            // plain values stand there, without the number format that was for the others (measured).
            var later = BookWriter.Extension(value, "{E15A36E0-9728-4e99-A89B-3F7291B0FE68}") is { } extension && extension.Elements().Any(e => Text(e, "pivotShowAs") != null);
            Output.U16(Math.Max(0, Array.IndexOf(Shown, Text(value, "showDataAs") ?? "normal"))).U16(Whole(value, "baseField", 0, fields - 1) ?? 0);
            Output.U16(Whole(value, "baseItem") switch { 1_048_828 => 0x7FFB, 1_048_829 => 0x7FFC, >= 0 and <= 0x7EF4 and var item => item, _ => 0 });
            Output.U16(owner.styles.NumberFormat(later ? 0 : Whole(value, "numFmtId") ?? 0));
            MaybeText(Maybe(Text(value, "name"), 255));
            Output.End();
        }

        /// <summary>
        /// The lines of an axis: how much of each is as in the one before, its kind and its items ([MS-XLS] 2.5.259). Where the
        /// data fields stand on the axis, too, a line says so and names the data field its total is of.
        /// </summary>
        void LineItems(List<XElement> lines, int[] fields, bool several, int values)
        {
            var place = Math.Max(0, Array.IndexOf(fields, -2));
            var now = new int[fields.Length];
            Output.Begin(Rt.SxLi);
            foreach (var line in lines)
            {
                var kind = Math.Max(0, Array.IndexOf(Lines, Text(line, "t") ?? "data"));
                var (grand, blank) = (kind == 0xD, kind == 0xE);
                var same = Math.Min(Whole(line, "r") ?? 0, fields.Length);
                var items = Children(line, "x").Select(x => Whole(x, "v", 0, 0x7EF4) ?? 0).Take(fields.Length - same).ToList();
                var many = several && !blank;
                var flags = (kind is > 0 and <= 0xD ? 0x200 : 0) | (grand ? 0x800 : 0) | (many ? 0x1000 : 0) | (many && (grand || kind > 0 && same < place) ? 1 : 0)
                    | (values > 0 ? Whole(line, "i", 0, Math.Min(values - 1, 255)) ?? 0 : 0) << 1;
                Output.U16(same).U16(kind).U16(same + items.Count).U16(flags);
                for (var i = 0; i < fields.Length; i++)
                {
                    if (i >= same)
                        now[i] = i < same + items.Count ? items[i - same] : NoItem;
                    Output.U16(now[i]);
                }
            }
            Output.End();
        }

        /// <summary>What the pivot table looks like as a whole ([MS-XLS] 2.4.282 SXEx) and the formats of parts of it.</summary>
        void PivotLook(XElement table, XElement? location, PivotData data, List<XElement> fields, int[] rows, int[] columns, XElement? selection)
        {
            var formats = Children(Child(table, "formats"), "format").Where(f => Text(f, "action") is null or "formatting" or "blank").ToList();
            // Shown in place of an error, in place of nothing, and what a program notes; then the names of three styles.
            string?[] texts = [.. new[] { "errorCaption", "missingCaption", "tag", "pageStyle", "pivotTableStyle", "vacatedStyle" }.Select(n => Maybe(Text(table, n), 255))];
            Output.Begin(Rt.SxEx).U16(formats.Count);
            for (var i = 0; i < 3; i++)
                Output.U16(texts[i]?.Length ?? 0xFFFF);
            Output.U16(selection != null ? 1 : 0).U16(Whole(location, "rowPageCount", 0, 0x7FFF) ?? 0).U16(Whole(location, "colPageCount", 0, 255) ?? 0);
            Output.U32((uint)(Marks(table, ("pageOverThenDown", 1, false), ("enableWizard", 0x1_0000, true), ("enableDrill", 0x2_0000, true), ("enableFieldProperties", 0x4_0000, true),
                ("preserveFormatting", 0x8_0000, true), ("mergeItem", 0x10_0000, false), ("showError", 0x20_0000, false), ("showMissing", 0x40_0000, true), ("subtotalHiddenItems", 0x80_0000, false))
                | (Whole(table, "pageWrap", 0, 255) ?? 0) << 1 | 0x200));
            for (var i = 3; i < 6; i++)
                Output.U16(texts[i]?.Length ?? 0xFFFF);
            foreach (var text in texts)
            {
                if (text != null)
                    Output.Uncounted(text);
            }
            Output.End();
            if (selection != null)
                PivotSelection(selection, fields, rows, columns);
            foreach (var format in formats)
            {
                var look = Text(format, "action") != "blank" && Whole(format, "dxfId") is { } id && id < owner.Differential.Count ? new BiffWriter() : null;
                if (look != null)
                {
                    new DifferentialFormat(owner.Differential[Whole(format, "dxfId")!.Value], owner.styles).Write(look, counted: false);
                    // The formats of pivot tables say so of themselves.
                    look.PutI32(2, look.I32At(2) | 4 << 16);
                }
                Output.Begin(Rt.SxFormat).U16(look != null ? 1 : 0).U16(look?.Length ?? 0).End();
                owner.PivotRule(Output, Child(format, "pivotArea"), rows, columns, fields);
                if (look != null)
                    Output.Begin(Rt.SxDxf).Bytes(look.Written).End();
            }
        }
    }

    sealed partial class SheetRecords
    {
        /// <summary>The part of a pivot table that is selected ([MS-XLS] 2.4.302 SxSelect), its pane as the sheet's own selection has it.</summary>
        void PivotSelection(XElement selection, List<XElement> fields, int[] rows, int[] columns)
        {
            int Line(string name) => Whole(selection, name, 0, 0xFFFF) ?? 0;
            var most = Line("max");
            Output.Begin(Rt.SxSelect).U16(0).U8(Child(View(0), "pane") == null ? 3 : PaneOf(selection, "pane")).U8(0).U16(PivotAxis(Text(selection, "axis")) & 7).U16(Line("dimension"));
            Output.U16(Math.Clamp(Line("start"), Math.Min(Line("min"), most), most)).U16(Math.Min(Line("count"), most)).U16(Math.Min(Line("min"), most)).U16(most);
            Output.U16(Line("activeRow")).U16(Line("activeCol")).U16(Line("previousRow")).U16(Line("previousCol"));
            Output.U16((Whole(selection, "click", 0, 31) ?? 0) | Marks(selection, ("label", 0x20, false), ("data", 0x40, false), ("showHeader", 0x80, false), ("extendable", 0x200, false))).End();
            owner.PivotRule(Output, Child(selection, "pivotArea"), rows, columns, fields);
        }
    }

    /// <summary>
    /// An area of a pivot table: its kind, and the fields and items it is of ([MS-XLS] 2.4.286 SxRule, 2.4.284 SxFilt, 2.4.289
    /// SxItm).
    /// </summary>
    void PivotRule(BiffWriter output, XElement? area, int[] rows, int[] columns, List<XElement>? fields)
    {
        var references = Children(Child(area, "references"), "reference").ToList();
        var offset = Text(area, "offset") is { } place && RangeRef.TryParse(place, out var range) ? range : (RangeRef?)null;
        var field = Whole(area, "field", 0, 0xFE);
        output.Begin(Rt.SxRule).U8(Whole(area, "fieldPosition", 0, 0xFE) ?? 0xFF).U8(field ?? 0xFF);
        output.U16(RuleMarks(area, offset != null) | (SheetRecords.Marks(area, ("cacheIndex", 0x4000, false)))).U16(0).U16(references.Count);
        if (offset is { } part)
            output.U8(part.Row).U8(part.LastRow).U8(part.Column).U8(part.LastColumn);
        output.End();
        foreach (var reference in references)
        {
            var (of, axis, position, items) = Reference(reference, rows, columns, fields);
            output.Begin(Rt.SxFilt).U32((uint)axis | (uint)position << 6 | (uint)(of & 0x3FF) << 16 | (Flag(reference, "selected", true) ? 0x400_0000u : 0)).U16(ReferenceTotals(reference)).U16(items.Count).End();
            if (items.Count == 0)
                continue;
            output.Begin(Rt.SxItm);
            foreach (var item in items)
                output.U16(item);
            output.End();
        }
    }

    /// <summary>The axis, the kind and the other marks of an area, as both ways to write one have them.</summary>
    static int RuleMarks(XElement? area, bool offset) =>
        SheetRecords.PivotAxis(Text(area, "axis")) | SheetRecords.AreaKind(Text(area, "type")) << 4 | (offset ? 0x100 : 0)
        | SheetRecords.Marks(area, ("dataOnly", 0x200, true), ("labelOnly", 0x400, false), ("grandRow", 0x800 | 0x2000, false), ("grandCol", 0x1000 | 0x8000, false));

    /// <summary>The field of a reference (-2 for the data fields), the axis it is on, its place there, and the items named.</summary>
    static (int Field, int Axis, int Position, List<int> Items) Reference(XElement reference, int[] rows, int[] columns, List<XElement>? fields)
    {
        var field = SheetRecords.ReferenceField(reference);
        var items = Children(reference, "x").Select(x => Whole(x, "v", 0, 0x7EF4) ?? 0).ToList();
        // The data fields stand on an axis where there are several of them.
        if (field == -2)
            return Array.IndexOf(rows, -2) is >= 0 and var row ? (field, 1, row, items) : Array.IndexOf(columns, -2) is >= 0 and var column ? (field, 2, column, items) : (field, 8, 0, items);
        var axis = fields != null && (uint)field < (uint)fields.Count ? SheetRecords.PivotAxis(Text(fields[field], "axis")) : 0;
        var position = axis switch { 1 => Array.IndexOf(rows, field), 2 => Array.IndexOf(columns, field), _ => 0 };
        return (field, axis, Math.Clamp(position, 0, 0x3FF), items);
    }

    /// <summary>Which totals of a field a reference is to; the first bit stands for the data themselves.</summary>
    static int ReferenceTotals(XElement reference)
    {
        var totals = 0;
        for (var i = 0; i < PivotTotals.Length; i++)
            totals |= Flag(reference, PivotTotals[i] + "Subtotal") ? 2 << i : 0;
        return totals == 0 ? 1 : totals;
    }

    /// <summary>The same area as later versions write it ([MS-XLS] 2.2.5.1.1.1.11 SxcSXrule class), with what they added.</summary>
    static void PivotRuleAdded(BiffWriter output, XElement area, int[] rows, int[] columns, List<XElement> fields)
    {
        var references = Children(Child(area, "references"), "reference").ToList();
        var offset = Text(area, "offset") is { } place && RangeRef.TryParse(place, out var range) ? range : (RangeRef?)null;
        Addition(output, OfRule, 0x00).Zeros(6).End();
        Addition(output, OfRule, 0x13).Zeros(6).U32((uint)(RuleMarks(area, offset != null) | SheetRecords.Marks(area, ("collapsedLevelsAreSubtotals", 0x1_0000, false)))).U16(Flag(area, "outline", true) ? 2 : 0);
        if (offset is { } part)
            output.U8(part.Row).U8(part.LastRow).U8(part.Column).U8(part.LastColumn);
        else
            output.Zeros(4);
        output.I32(references.Count).I32(Whole(area, "fieldPosition") ?? 0).I32(Whole(area, "field") ?? -1).End();
        foreach (var reference in references)
        {
            var (of, axis, position, items) = Reference(reference, rows, columns, fields);
            Addition(output, OfRuleFilter, 0x00).Zeros(6).End();
            Addition(output, OfRuleFilter, 0x14).Zeros(6).U16(axis | (Flag(reference, "selected", true) ? 0x10 : 0)).U16(ReferenceTotals(reference)).I32(position).I32(of).I32(items.Count).End();
            if (items.Count > 0)
            {
                Addition(output, OfRuleFilter, 0x15).Zeros(6);
                foreach (var item in items)
                    output.U16(item);
                output.End();
            }
            Closing(output, OfRuleFilter);
        }
        Closing(output, OfRule);
    }

    sealed partial class SheetRecords
    {
        /// <summary>
        /// What versions since 2002 added to a pivot table ([MS-XLS] 2.2.5.3): its layout and that of its fields, its style,
        /// its conditional formats and its filters by labels, dates and values.
        /// </summary>
        void PivotAdditions(XElement table, string name, PivotData data, List<XElement> fields, int[] rows, int[] columns, int values)
        {
            AdditionText(Output, OfView, 0x00, name);
            Addition(Output, OfView, 0x02).U8(Whole(table, "createdVersion", 0, 255) ?? 0);
            Output.U16(1 | Marks(table, ("editData", 2, false), ("disableFieldList", 4, false), ("showMultipleLabel", 0x40, true)) | (Flag(table, "showCalcMbrs", true) ? 0 : 0x10)
                | (Flag(table, "visualTotals", true) ? 0 : 0x20) | (Flag(table, "showDataDropDown", true) ? 0 : 0x100)).Zeros(3).End();
            var layout = (uint)Marks(table, ("compact", 1, true), ("outline", 2, false), ("outlineData", 4, false), ("compactData", 8, true), ("published", 0x20, false),
                ("printDrill", 0x20_0000, false), ("showMemberPropertyTips", 0x40_0000, true));
            layout |= (Flag(table, "gridDropZones") ? 0u : 0x10) | (Flag(table, "immersive", true) ? 0u : 0x40) | (Flag(table, "multipleFieldFilters", true) ? 0u : 0x80) | (Flag(table, "customListSort", true) ? 0u : 0x400)
                | (Flag(table, "showDrill", true) ? 0u : 0x10_0000) | (Flag(table, "showDataTips", true) ? 0u : 0x80_0000) | (Flag(table, "showHeaders", true) ? 0u : 0x8000_0000);
            Addition(Output, OfView, 0x19).U32(layout | (uint)(Whole(table, "indent", 0, 127) ?? 1) << 24).U16(0).End();
            for (var i = 0; i < fields.Count; i++)
            {
                var field = fields[i];
                var looks = Marks(field, ("compact", 8, true), ("nonAutoSortDefault", 0x10, false)) | (Flag(field, "includeNewItemsInFilter") ? 0 : 0x20);
                var sorted = AutoSort(field).Area;
                // A field of which there is nothing more to say is left out.
                if (looks == 0 && !Flag(field, "autoShow") && sorted == null)
                    continue;
                AdditionText(Output, OfField, 0x00, PivotName(Text(data.Fields[i], "name")));
                Addition(Output, OfField, 0x19).U32((uint)looks).U16(0).End();
                Mark(Output, OfField, 2);
                if (Flag(field, "autoShow"))
                    Addition(Output, OfField, 0x37).I32(Whole(field, "itemPageCount", 1) ?? 10).U16(0).End();
                if (sorted is { } area)
                {
                    Addition(Output, OfAutoSort, 0x00).I32(Text(field, "sortType") == "ascending" ? 1 : 0).U16(0).End();
                    PivotRuleAdded(Output, area, rows, columns, fields);
                    Closing(Output, OfAutoSort);
                }
                Mark(Output, OfField, 0xFF);
                Closing(Output, OfField);
            }
            var style = Child(table, "pivotTableStyleInfo");
            var called = PivotName(Text(style, "name"));
            Addition(Output, OfView, 0x1E).Zeros(6);
            Output.U16(Marks(style, ("showLastColumn", 2, false), ("showRowStripes", 4, false), ("showColStripes", 8, false), ("showRowHeaders", 0x10, false), ("showColHeaders", 0x20, false))).U16(called.Length);
            foreach (var c in called)
                Output.U16(c);
            Output.End();
            if (Text(table, "rowHeaderCaption") is { } rowCaption)
                AdditionText(Output, OfView, 0x21, PivotName(rowCaption));
            if (Text(table, "colHeaderCaption") is { } columnCaption)
                AdditionText(Output, OfView, 0x22, PivotName(columnCaption));
            Mark(Output, OfView, 2);
            PivotConditions(table, fields, rows, columns);
            PivotFilters(table, fields.Count, values);
            Mark(Output, OfView, 0xFF);
            Closing(Output, OfView);
        }

        /// <summary>The areas the conditional formats of the sheet have that follow the pivot table, by their priority.</summary>
        void PivotConditions(XElement table, List<XElement> fields, int[] rows, int[] columns)
        {
            var conditions = Children(Child(table, "conditionalFormats"), "conditionalFormat").ToList();
            if (conditions.Count == 0)
                return;
            Addition(Output, OfFormats, 0x00).I32(conditions.Count).U16(0).End();
            foreach (var condition in conditions)
            {
                var areas = Children(Child(condition, "pivotAreas"), "pivotArea").ToList();
                Addition(Output, OfFormat, 0x35).Zeros(6).I32(Text(condition, "scope") switch { "data" => 1, "field" => 2, _ => 0 });
                Output.I32(Text(condition, "type") switch { "all" => 1, "row" => 2, "column" => 3, _ => 0 }).I32(Whole(condition, "priority") ?? 0).I32(areas.Count).End();
                foreach (var area in areas)
                    PivotRuleAdded(Output, area, rows, columns, fields);
                Closing(Output, OfFormat);
            }
            Closing(Output, OfFormats);
        }

        /// <summary>The kinds of filters of pivot tables in the order of their numbers from 1 on ([MS-XLS] 2.5.258 SxFT).</summary>
        static readonly string[] PivotFilterKinds = ["count", "percent", "sum", "captionEqual", "captionNotEqual", "captionBeginsWith", "captionNotBeginsWith", "captionEndsWith", "captionNotEndsWith",
            "captionContains", "captionNotContains", "captionGreaterThan", "captionGreaterThanOrEqual", "captionLessThan", "captionLessThanOrEqual", "captionBetween", "captionNotBetween",
            "valueEqual", "valueNotEqual", "valueGreaterThan", "valueGreaterThanOrEqual", "valueLessThan", "valueLessThanOrEqual", "valueBetween", "valueNotBetween",
            "dateEqual", "dateOlderThan", "dateNewerThan", "dateBetween", "tomorrow", "today", "yesterday", "nextWeek", "thisWeek", "lastWeek", "nextMonth", "thisMonth", "lastMonth",
            "nextQuarter", "thisQuarter", "lastQuarter", "nextYear", "thisYear", "lastYear", "yearToDate", "Q1", "Q2", "Q3", "Q4", "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8", "M9", "M10", "M11", "M12",
            "dateNotEqual", "dateOlderThanOrEqual", "dateNewerThanOrEqual", "dateNotBetween"];

        /// <summary>The kind the filter of the items themselves has that goes with a filter of dates ([MS-XLS] 2.5.41 CFT).</summary>
        static int ItemFilter(int kind) => kind switch
        {
            <= 3 => 3,
            // Tomorrow to the year to date stand in the same order from 8 on, then the quarters and the months.
            >= 0x1E and <= 0x3D => kind - 0x1E + 8,
            // What compares, with texts, numbers or dates, is no kind of its own (measured).
            _ => 0,
        };

        void PivotFilters(XElement table, int fields, int values)
        {
            var filters = Children(Child(table, "filters"), "filter").Where(f => Array.IndexOf(PivotFilterKinds, Text(f, "type")) >= 0 && Whole(f, "fld") < fields).ToList();
            if (filters.Count == 0)
                return;
            Addition(Output, OfFilters, 0x00).I32(filters.Count).U16(0).End();
            foreach (var filter in filters)
            {
                var kind = Array.IndexOf(PivotFilterKinds, Text(filter, "type")) + 1;
                Addition(Output, OfFilter, 0x00).I32(Whole(filter, "id") ?? 0).U16(0).End();
                Addition(Output, OfFilter, 0x38).Zeros(6).I32(Whole(filter, "fld") ?? 0).I32(kind is >= 4 and <= 0x11 ? Whole(filter, "mpFld", 0, fields - 1) ?? -1 : -1).I32(kind).I32(-1);
                // The data field a filter of values asks, and no measure of a cube; both nothing (0) for the others.
                Output.I32(Whole(filter, "iMeasureFld", 0, Math.Max(0, values - 1)) ?? 0).I32(kind is <= 3 or >= 0x12 and <= 0x19 ? -1 : 0).End();
                if (Text(filter, "name") is { Length: > 0 } name)
                    AdditionText(Output, OfFilter, 0x2F, PivotName(name));
                if (Text(filter, "description") is { Length: > 0 } description)
                    AdditionText(Output, OfFilter, 0x39, PivotName(description));
                if (kind is >= 4 and <= 0x11)
                {
                    if (Text(filter, "stringValue1") is { } first)
                        AdditionText(Output, OfFilter, 0x3A, PivotName(first));
                    if (Text(filter, "stringValue2") is { } second)
                        AdditionText(Output, OfFilter, 0x3B, PivotName(second));
                }
                PivotCriteria(Child(Child(filter, "autoFilter"), "filterColumn"), kind);
                Closing(Output, OfFilter);
            }
            Closing(Output, OfFilters);
        }

        /// <summary>What a filter lets through, as an autofilter would say it: the first or last so many, or one or two comparisons.</summary>
        void PivotCriteria(XElement? column, int kind)
        {
            Addition(Output, OfFilter, 0x3C).Zeros(6).I32(ItemFilter(kind));
            if (kind <= 3)
            {
                var top = Child(column, "top10");
                // By their number or by a percentage; a sum is said by the filter alone (measured).
                Output.I32(1).I32(kind == 2 ? 2 : 1).U16(Flag(top, "top", true) ? 1 : 0).F64(Number(top, "val") ?? 10).Zeros(14).End();
                return;
            }
            if (kind is >= 0x1E and <= 0x3D)
            {
                // Two bounds of days, which are worked out when the filter runs; the quarters and months have none (measured).
                Output.I32(kind < 0x2E ? 2 : 0).Zeros(28).End();
                return;
            }
            var custom = Child(column, "customFilters");
            var comparisons = Children(custom, "customFilter").Take(2).Select(f => (Text(f, "operator"), Text(f, "val") ?? "")).ToList();
            if (custom == null && Children(Child(column, "filters"), "filter").Take(2).Select(f => ((string?)null, Text(f, "val") ?? "")).ToList() is { Count: > 0 } listed)
                comparisons = listed;
            Output.I32(comparisons.Count);
            var words = new string?[2];
            for (var i = 0; i < 2; i++)
            {
                if (i >= comparisons.Count)
                {
                    Output.Zeros(10);
                    continue;
                }
                var (sign, value) = comparisons[i];
                var compared = sign switch { "lessThan" => 1, "lessThanOrEqual" => 3, "greaterThan" => 4, "notEqual" => 5, "greaterThanOrEqual" => 6, _ => 2 };
                if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && kind > 0x11)
                    Output.U8(4).U8(compared).F64(number);
                else
                {
                    words[i] = Cut(XString.Decode(value), PivotText);
                    // Compared as it is, or as a pattern, which "not equal" always is (measured).
                    Output.U8(6).U8(compared).U8(compared == 5 || words[i]!.AsSpan().ContainsAny('*', '?', '~') ? 0 : 1).Zeros(7);
                }
            }
            var joined = comparisons.Count > 1 && Flag(custom, "and") ? 1 : 2;
            Output.I32(joined).I32(comparisons.Count > 1 ? joined : 0).End();
            for (var i = 0; i < 2; i++)
            {
                if (words[i] is { } word)
                    AdditionText(Output, OfFilter, 0x3D + i, word);
            }
        }
    }
}
