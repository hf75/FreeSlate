using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Pivot;
using static FreeSlate.Xlsx.Xls.PivotNumbers;

namespace FreeSlate.Xlsx.Xls;

// The data of pivot tables: the globals say where each comes from ([MS-XLS] 2.1.7.20.3), a stream of its own holds its fields
// with their items, its records and the formulas of what is calculated (2.1.7.12).
sealed partial class LaterParts
{
    /// <summary>The data of pivot tables as the file has it.</summary>
    sealed class PivotRead
    {
        /// <summary>What the data come from: a range (1), a connection (2), several ranges (4), the scenarios of a sheet (0x10); and the number of the stream they are kept in.</summary>
        public int Kind, Stream;

        /// <summary>How the data are fetched, and the connection they are fetched by.</summary>
        public QueryRead? Query;
        public ConnectionRead? Connection;

        /// <summary>The ranges the data come from, and those of them that are of other workbooks, with the address of each.</summary>
        public XElement? Source;
        public readonly List<(XElement Range, string Target)> Outside = [];

        /// <summary>How many items no record has any more are kept (-1: as many as seems good), and the versions that made the data, refreshed them last and may refresh them.</summary>
        public int Missing = -1, Created = 1, Refreshed, Least;

        /// <summary>When the data were refreshed last.</summary>
        public double? Date;

        /// <summary>What later versions say: that the data may be refreshed (1), and are not to be used before they are (2); null where the marks of the data say it.</summary>
        public int? Refresh;

        /// <summary>The marks of the data: that they are kept (1), are not valid (2), are refreshed on opening (4), take little memory (8), are fetched in the background (0x10), may be refreshed (0x20).</summary>
        public int Marks;
        public string? User;
        public int Count;
        public List<PivotFieldRead> Fields = [];
        public readonly List<PivotItemRead> Calculated = [];
        public PivotRecords Records = PivotRecords.Empty(0);

        /// <summary>The number the workbook's pivot tables name the data by, and the part it has become; 0 where it could not be read.</summary>
        public int Id;
        public string Part = "";
    }

    /// <summary>A field of the data of pivot tables: one of the source, one that groups another's items, or a calculated one.</summary>
    sealed class PivotFieldRead
    {
        public string Name = "";

        /// <summary>The marks of the field ([MS-XLS] 2.4.283 SXFDB), the field that groups it, the one it groups, the type its source gives it.</summary>
        public int Marks, Parent, Base, Type;

        /// <summary>Whether it is one of the source, whose values the records hold.</summary>
        public bool Own;
        public readonly List<PivotValue> Groups = [], Shared = [];

        /// <summary>For each item of the field it groups the group that one is in, or the steps it groups by.</summary>
        public int[] Grouped = [];
        public XElement? Range;
        public PivotFormulaRead? Formula;

        /// <summary>Whether the records name its values by their places among its items.</summary>
        public bool Shares => (Marks & 1) != 0;

        /// <summary>What a pivot table lists of it: the groups where it groups, else its items.</summary>
        public List<PivotValue> Items => Groups.Count > 0 ? Groups : Shared;
    }

    /// <summary>A calculated item: its formula, the area that says which item it is, and the field it is said to be of (-1 for none).</summary>
    sealed record PivotItemRead(PivotFormulaRead Formula, XElement Area, int Field);

    /// <summary>A formula over fields or items, which its tokens name by their places in a list.</summary>
    sealed record PivotFormulaRead(XlsFormula Formula, List<PivotTerm> Terms);

    /// <summary>Records taken one after the other: of those the workbook or a sheet has, or of a stream of their own.</summary>
    sealed class RecordReader
    {
        readonly List<BiffRecord>? records;
        readonly byte[] stream = [];

        /// <summary>The place of the next record: in the list, or of its first byte in the stream.</summary>
        public int At;

        public RecordReader(List<BiffRecord> records, int at) => (this.records, At) = (records, at);

        public RecordReader(byte[] stream) => this.stream = stream;

        /// <summary>The kind of the next record; 0 behind the last.</summary>
        public ushort Next => records != null ? At < records.Count ? records[At].Type : (ushort)0 : At + 4 <= stream.Length ? BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(At)) : (ushort)0;

        /// <summary>The next record; null where it is of another kind.</summary>
        public BiffRecord? Take(ushort type) => Next == type ? Take() : null;

        public BiffRecord Take()
        {
            if (Next == 0)
                throw new InvalidDataException("The records of a pivot table end too early.");
            var record = records != null ? records[At++] : Record(stream, ref At);
            record.Position = 0;
            return record;
        }

        /// <summary>What Excel 2000 and later say more of a query, where it stands here.</summary>
        public void Extension(QueryRead query)
        {
            if (records == null || Next != Rt.DbQueryExt)
                return;
            QueryExtension(records, ref At, query);
            At++;
        }
    }

    readonly List<PivotRead> pivots = [];

    // ------------------------------------------------------------------------------------------------------------
    // Where the data come from

    /// <summary>Reads what the globals say of the data of pivot tables, and the data; damaged ones keep their place, by which the pivot tables name them.</summary>
    void PivotData()
    {
        var storage = file.Storage(Storage);
        for (var at = 0; at < globals.Count; at++)
        {
            if (globals[at].Type != Rt.SxStreamId)
                continue;
            var pivot = new PivotRead();
            pivots.Add(pivot);
            Try(() => PivotSource(pivot, ref at));
            if (storage?.Stream(pivot.Stream.ToString("X4", CultureInfo.InvariantCulture)) is { } data)
                Try(() => PivotStream(pivot, new RecordReader(data)));
        }
    }

    /// <summary>The records of the globals for one piece of data; the place moves to the last of them.</summary>
    void PivotSource(PivotRead pivot, ref int at)
    {
        var reader = new RecordReader(globals, at);
        pivot.Stream = reader.Take().U16();
        if (reader.Take(Rt.SxVs) is { } kind)
            pivot.Kind = kind.U16();
        switch (pivot.Kind)
        {
            case 1 when reader.Next is Rt.DConRef or Rt.DConName or Rt.DConBin:
                pivot.Source = PivotRange(pivot, "worksheetSource", reader.Take(), []);
                break;
            case 2 when reader.Next == Rt.DbQuery:
                var place = reader.At;
                pivot.Query = Query(globals, ref place, -1);
                reader.At = place + 1;
                break;
            case 4 when reader.Take(Rt.SxTbl) is { } ranges:
                pivot.Source = PivotRanges(pivot, ranges, reader);
                break;
        }
        var additions = Additions(reader);
        at = reader.At - 1;
        for (var i = 0; i < additions.Count; i++)
        {
            var (kindOf, what, data) = additions[i];
            switch (kindOf, what)
            {
                case (OfCache, 0x02):
                    data.Skip(6);
                    (pivot.Missing, pivot.Refreshed, pivot.Least, pivot.Date) = (data.I32(), Version(data.U8()), Version(data.U8()), data.F64());
                    break;
                case (OfCache, 0x18):
                    pivot.Created = Version(data.U8());
                    break;
                case (OfCache, 0x34):
                    pivot.Refresh = data.I32();
                    break;
                case (OfQuery, 0x05) when pivot.Query is { } query:
                    query.File = AdditionText(additions, ref i);
                    break;
                case (OfQuery, 0x06) when pivot.Query is { } query:
                    query.Made = AdditionText(additions, ref i);
                    break;
            }
        }
        static int Version(int version) => version == 0xFF ? 0 : version;
    }

    /// <summary>What versions since 2002 say of the data or a pivot table: each record's class, what it says of it, and the record, read up to there ([MS-XLS] 2.5.253 SXAddlHdr).</summary>
    static List<(int Kind, int What, BiffRecord Data)> Additions(RecordReader reader)
    {
        var additions = new List<(int, int, BiffRecord)>();
        while (reader.Take(Rt.SxAddl) is { } record)
        {
            record.Skip(4);
            additions.Add((record.U8(), record.U8(), record));
        }
        return additions;
    }

    /// <summary>A text of theirs: how long it is, and its pieces, each in a record of the same kind ([MS-XLS] 2.5.257). The place moves to the last of them.</summary>
    static string AdditionText(List<(int Kind, int What, BiffRecord Data)> additions, ref int at)
    {
        var (kind, what, data) = additions[at];
        var length = data.I32();
        data.Skip(2);
        var text = new StringBuilder(length > 0 ? data.XLUnicodeString() : "");
        while (text.Length < length && at + 1 < additions.Count && additions[at + 1].Kind == kind && additions[at + 1].What == what)
        {
            var more = additions[++at].Data;
            more.Skip(6);
            text.Append(more.XLUnicodeString());
        }
        return text.ToString();
    }

    /// <summary>A range or a name the data are read from.</summary>
    static XElement PivotRange(PivotRead pivot, string element, BiffRecord record, ReadOnlySpan<(string, object?)> before)
    {
        var (range, name, sheet, target) = SourceOf(record);
        var source = Element(element, [.. before, ("ref", range), ("name", name), ("sheet", sheet)]);
        if (target != null)
            pivot.Outside.Add((source, target));
        return source;
    }

    /// <summary>Several ranges put together, and the items of up to four pages that tell them apart ([MS-XLS] 2.4.306 SXTbl).</summary>
    static XElement PivotRanges(PivotRead pivot, BiffRecord record, RecordReader reader)
    {
        var (count, places, marks) = (record.U16(), record.U16(), record.U16());
        var sources = new List<BiffRecord>();
        for (; count > 0 && reader.Next is Rt.DConRef or Rt.DConName or Rt.DConBin; count--)
            sources.Add(reader.Take());
        var items = new List<int[]>();
        for (; places > 0 && reader.Take(Rt.SxTbpg) is { } place; places--)
        {
            var row = new int[place.Remaining / 2];
            for (var i = 0; i < row.Length; i++)
                row[i] = place.I16();
            items.Add(row);
        }
        var pages = Element("pages", ("count", marks & 0x7FFF));
        for (var i = marks & 0x7FFF; i > 0 && reader.Take(Rt.SxTbrgiitm) is { } head; i--)
        {
            var (page, names) = (Element("page"), (int)head.U16());
            for (; names > 0 && reader.Take(Rt.SxString) is { } name; names--)
                page.Add(Element("pageItem", ("name", name.XLUnicodeString())));
            page.SetAttributeValue("count", page.Elements().Count());
            pages.Add(page);
        }
        var sets = Element("rangeSets", ("count", sources.Count));
        for (var i = 0; i < sources.Count; i++)
        {
            var at = i < items.Count ? items[i] : [];
            object? Page(int number) => number < at.Length && at[number] >= 0 ? at[number] : null;
            sets.Add(PivotRange(pivot, "rangeSet", sources[i], [("i1", Page(0)), ("i2", Page(1)), ("i3", Page(2)), ("i4", Page(3))]));
        }
        return With(Element("consolidation", ("autoPage", Bit(marks, 0x8000, true))), pages.HasElements ? pages : null, sets);
    }

    /// <summary>What a connection needs to know of the data it fetches, and the connection.</summary>
    void PivotConnections()
    {
        foreach (var pivot in pivots)
        {
            if (pivot.Query is not { } query)
                continue;
            // That the data are kept is said of them, not of the connection.
            (query.Background, query.OnLoad, query.Kept) = ((pivot.Marks & 0x10) != 0, (pivot.Marks & 4) != 0, false);
            pivot.Connection = Connection("", pivot.Stream, query);
        }
    }

    // ------------------------------------------------------------------------------------------------------------
    // The data

    /// <summary>The records of the source by the items they share, the items each field has, and the fields that group others or are calculated.</summary>
    void PivotStream(PivotRead pivot, RecordReader reader)
    {
        var head = reader.Take(Rt.SxDb) ?? throw new InvalidDataException("The data of a pivot table have no beginning.");
        pivot.Count = head.I32();
        head.Skip(2);
        pivot.Marks = head.U16();
        head.Skip(2);
        var (own, all) = (head.U16(), head.U16());
        head.Skip(2 + 2);
        pivot.User = head.Remaining >= 2 ? Maybe(head, head.U16()) : null;
        if (reader.Take(Rt.SxDbEx) is { } more)
            pivot.Date ??= more.F64();
        while (reader.Next == Rt.SxFmla)
        {
            var formula = PivotFormula(reader);
            var area = Area(reader) ?? throw new InvalidDataException("A calculated item of a pivot table is not said.");
            var field = -1;
            if (reader.Take(Rt.SxFormula) is { } of)
            {
                of.Skip(2);
                field = of.I16();
            }
            pivot.Calculated.Add(new(formula, area, field));
        }
        var fields = new List<PivotFieldRead>();
        for (var f = 0; f < all; f++)
            fields.Add(PivotField(reader, f < own));
        pivot.Records = (pivot.Marks & 1) != 0 ? PivotRows(reader, fields, pivot.Count) : PivotRecords.Empty(all);
        pivot.Fields = fields;
    }

    /// <summary>A text whose length stood before it: 0xFFFF for none.</summary>
    static string? Maybe(BiffRecord record, int length) => length == 0xFFFF ? null : record.XLUnicodeStringNoCch(length);

    /// <summary>A field with its items ([MS-XLS] 2.4.283 SXFDB).</summary>
    PivotFieldRead PivotField(RecordReader reader, bool own)
    {
        var record = reader.Take(Rt.SxFdb) ?? throw new InvalidDataException("A field of a pivot table's data is missing.");
        var field = new PivotFieldRead { Marks = record.U16(), Parent = record.U16(), Base = record.U16() };
        record.Skip(2);
        var (groups, grouped, shared) = (record.U16(), record.U16(), record.U16());
        field.Name = record.XLUnicodeString();
        // The fields of the source come first; behind them stand those that group others and those with a formula.
        field.Own = own && (field.Marks & 0x8000) == 0;
        if (reader.Take(Rt.SxFdbType) is { } type)
            field.Type = type.I16();
        // The specification has a formula before the items, Excel writes it behind them (measured).
        if (reader.Next == Rt.SxFmla)
            field.Formula = PivotFormula(reader);
        for (; groups > 0; groups--)
            field.Groups.Add(PivotItem(reader));
        if (grouped > 0 && reader.Take(Rt.SxIsxoper) is { } places)
        {
            field.Grouped = new int[Math.Min(grouped, places.Remaining / 2)];
            for (var i = 0; i < field.Grouped.Length; i++)
                field.Grouped[i] = places.U16();
        }
        if (reader.Take(Rt.SxRng) is { } range)
        {
            var marks = range.U16();
            var step = marks >> 2 & 7;
            var (first, last) = (PivotItem(reader), PivotItem(reader));
            var every = reader.Take(Rt.SxInt) is { } whole ? whole.I16() : PivotItem(reader).Number;
            var dates = first.Kind == PivotValueKind.Date;
            object? Bound(PivotValue value, bool date) => date != dates ? null : date ? PivotValue.DateText(value.Number, book.Date1904) : value.Number;
            field.Range = Element("rangePr", ("autoStart", Bit(marks, 1, true)), ("autoEnd", Bit(marks, 2, true)), ("groupBy", step == 0 ? null : Steps[step]), ("startNum", Bound(first, false)), ("endNum", Bound(last, false)),
                ("startDate", Bound(first, true)), ("endDate", Bound(last, true)), ("groupInterval", every == 1 ? null : every));
        }
        for (; shared > 0; shared--)
            field.Shared.Add(PivotItem(reader));
        if (reader.Next == Rt.SxFmla)
            field.Formula = PivotFormula(reader);
        return field;
    }

    /// <summary>A value of the data: what a record is shows its kind.</summary>
    PivotValue PivotItem(RecordReader reader)
    {
        var record = reader.Take();
        switch (record.Type)
        {
            case Rt.SxNum:
                return PivotValue.FromNumber(record.F64() is var number && double.IsFinite(number) ? number : 0);
            case Rt.SxString:
                return PivotValue.FromText(Maybe(record, record.U16()) ?? "");
            case Rt.SxBool:
                return PivotValue.FromLogical(record.U16() != 0);
            case Rt.SxErr:
                return PivotValue.FromError((CellError)(byte)record.U16());
            case Rt.SxDtr:
                // As a sheet counts days, with a 29 February 1900: a day before it the .xlsx names a day earlier (measured).
                var (year, month, day) = (record.U16(), record.U16(), record.U8());
                var seconds = record.U8() * 3600 + record.U8() * 60 + record.U8();
                return PivotValue.FromDate((DateSerial.FromDate(year, month, day, book.Date1904) ?? 0) + seconds / 86_400.0);
            case Rt.SxNil:
                return PivotValue.Missing;
            default:
                throw new InvalidDataException("An item of a pivot table's data is of no kind there is.");
        }
    }

    /// <summary>The records of the source: of the fields with items the places of those, of the others the values ([MS-XLS] 2.4.276 SXDBB).</summary>
    PivotRecords PivotRows(RecordReader reader, List<PivotFieldRead> fields, int count)
    {
        var (items, values) = (new List<int>?[fields.Count], new List<PivotValue>?[fields.Count]);
        for (var f = 0; f < fields.Count; f++)
        {
            if (!fields[f].Own)
                continue;
            if (fields[f].Shares)
                items[f] = [];
            else
                values[f] = [];
        }
        var shares = Array.Exists(items, i => i != null);
        if (!shares && !Array.Exists(values, v => v != null))
            return PivotRecords.Empty(fields.Count);
        var rows = 0;
        for (; rows < count && reader.Next is not (0 or Rt.Eof); rows++)
        {
            var record = shares ? reader.Take(Rt.SxDbb) ?? throw new InvalidDataException("A record of a pivot table's data is missing.") : null;
            for (var f = 0; f < fields.Count; f++)
                items[f]?.Add(Math.Min((fields[f].Marks & 0x200) != 0 ? record!.U16() : record!.U8(), fields[f].Shared.Count - 1));
            for (var f = 0; f < fields.Count; f++)
                values[f]?.Add(PivotItem(reader));
        }
        var own = new int[rows];
        Array.Fill(own, -1);
        return PivotRecords.Make(rows, [.. items.Select((list, f) => list?.ToArray() ?? (values[f] != null ? own : null))], [.. values.Select(list => list?.ToArray())]);
    }

    /// <summary>The value each record has of a field.</summary>
    static PivotValue[] Values(PivotRead pivot, int f)
    {
        var values = new PivotValue[pivot.Records.Count];
        for (var r = 0; r < values.Length; r++)
            values[r] = pivot.Records.Value(r, f, pivot.Fields[f].Shared);
        return values;
    }

    // ------------------------------------------------------------------------------------------------------------
    // The parts

    /// <summary>Adds the parts of the data of pivot tables, and names them in the workbook.</summary>
    void PivotCaches()
    {
        var list = Element("pivotCaches");
        for (var i = 0; i < pivots.Count; i++)
        {
            var (pivot, id) = (pivots[i], i + 1);
            // Data without a source, or of a source the .xlsx has no word for.
            if (pivot.Fields.Count == 0 || pivot.Kind switch { 1 or 4 => pivot.Source == null, 2 => pivot.Connection == null, 0x10 => false, _ => true })
                continue;
            Try(() =>
            {
                var definition = Definition(pivot);
                var part = SheetParts.Free(package, "/xl/pivotCache/pivotCacheDefinition", ".xml");
                if ((pivot.Marks & 1) != 0)
                {
                    definition.SetAttributeValue(Relations + "id", SheetParts.Add(package, part, SheetParts.Free(package, "/xl/pivotCache/pivotCacheRecords", ".xml"),
                        pivot.Records.Write(Main.NamespaceName, book.Date1904), Office + "/pivotCacheRecords", ContentType + "pivotCacheRecords+xml"));
                }
                foreach (var (range, target) in pivot.Outside)
                    range.SetAttributeValue(Relations + "id", RangeEditor.AddRelationship(package, part, Office + "/externalLinkPath", target, external: true));
                var entry = Element("pivotCache", ("cacheId", id));
                entry.SetAttributeValue(Relations + "id", SheetParts.Add(package, BookPart, part, Bytes(definition), Office + "/pivotCacheDefinition", ContentType + "pivotCacheDefinition+xml"));
                list.Add(entry);
                (pivot.Id, pivot.Part) = (id, part);
            });
        }
        if (!list.HasElements)
            return;
        Put(Workbook, list, WorkbookOrder);
        changed = true;
    }

    XElement Definition(PivotRead pivot)
    {
        var (marks, saved) = (pivot.Marks, (pivot.Marks & 1) != 0);
        // Whether the data may be refreshed and are valid says a record of its own since 2007.
        var (refreshed, valid) = pivot.Refresh is { } later ? ((later & 1) != 0, (later & 2) == 0) : ((marks & 0x20) != 0, (marks & 2) == 0);
        var definition = Element("pivotCacheDefinition", ("invalid", valid ? null : true), ("saveData", saved ? null : false), ("refreshOnLoad", Bit(marks, 4)), ("optimizeMemory", Bit(marks, 8)), ("enableRefresh", refreshed ? null : false),
            ("refreshedBy", pivot.User), ("refreshedDate", pivot.Date), ("backgroundQuery", Bit(marks, 0x10)), ("missingItemsLimit", Unless(pivot.Missing, -1)), ("createdVersion", Unless(pivot.Created, 0)),
            ("refreshedVersion", Unless(pivot.Refreshed, 0)), ("minRefreshableVersion", Unless(pivot.Least, 0)), ("recordCount", saved ? pivot.Records.Count : pivot.Count),
            // What a version before 2007 made becomes of the new kind when it is refreshed (measured).
            ("upgradeOnRefresh", pivot.Created < 3 ? true : null));
        definition.Add(With(Element("cacheSource", ("type", pivot.Kind switch { 2 => "external", 4 => "consolidation", 0x10 => "scenario", _ => "worksheet" }), ("connectionId", pivot.Connection?.Number)), pivot.Source));
        var made = new HashSet<(long, int)>(pivot.Calculated.SelectMany(i => i.Area.Descendants(Main + "x")).Select(x => ((long)x.Parent!.Attribute("field")!, (int)x.Attribute("v")!)));
        definition.Add(With(Element("cacheFields", ("count", pivot.Fields.Count)), pivot.Fields.Select((_, f) => CacheField(pivot, f, made)).ToArray<object>()));
        if (pivot.Calculated.Count > 0)
        {
            definition.Add(With(Element("calculatedItems", ("count", pivot.Calculated.Count)), pivot.Calculated.Select(item =>
                With(Element("calculatedItem", ("field", item.Field >= 0 ? item.Field : null), ("formula", PivotText(pivot, item.Formula))), item.Area)).ToArray<object>()));
        }
        return definition;
    }

    XElement CacheField(PivotRead pivot, int f, HashSet<(long, int)> calculated)
    {
        var field = pivot.Fields[f];
        var element = Element("cacheField", ("name", field.Name), ("serverField", Bit(field.Marks, 0x2000)), ("uniqueList", (field.Marks & 0x4000) != 0 ? false : null), ("numFmtId", 0),
            ("formula", field.Formula == null ? null : PivotText(pivot, field.Formula)), ("sqlType", Unless(field.Type, 0)), ("databaseField", field.Own ? null : false));
        if (field.Own)
        {
            // Items no record has any more say so, if there are records.
            var saved = (pivot.Marks & 1) != 0;
            var used = new HashSet<int>();
            for (var r = 0; r < pivot.Records.Count; r++)
                used.Add(pivot.Records.Item(r, f));
            var kept = field.Shares ? field.Shared.Select((value, i) => calculated.Contains((f, i)) ? new SharedItem(value, Calculated: true) : new SharedItem(value, Lost: saved && !used.Contains(i))).ToList() : null;
            var items = PivotItems.Markup(Main, saved ? Values(pivot, f) : field.Shared, kept, book.Date1904);
            // Whether there are other things than dates the file says, for the items of scenarios it says no (measured).
            items.SetAttributeValue("containsNonDate", (field.Marks & 0x400) != 0 ? null : "0");
            element.Add(items);
        }
        var groups = field.Groups.Count > 0 || field.Range != null;
        var parent = (field.Marks & 8) != 0 && field.Parent < pivot.Fields.Count;
        if (groups || parent)
        {
            element.Add(With(Element("fieldGroup", ("par", parent ? field.Parent : null), ("base", groups && field.Base < pivot.Fields.Count ? field.Base : null)), field.Range,
                field.Range == null && field.Grouped.Length > 0
                    ? With(Element("discretePr", ("count", field.Grouped.Length)), field.Grouped.Select(g => Element("x", ("v", Math.Min(g, Math.Max(0, field.Groups.Count - 1))))).ToArray<object>()) : null,
                field.Groups.Count > 0
                    ? With(Element("groupItems", ("count", field.Groups.Count)), field.Groups.Select(value => PivotItems.Item(Main, value, book.Date1904)).ToArray<object>()) : null));
        }
        return element;
    }
}
