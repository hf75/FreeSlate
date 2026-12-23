using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

// The data of pivot tables: where each comes from stands in the globals ([MS-XLS] 2.1.7.20.3), the data itself in a stream of
// its own in the storage _SX_DB_CUR (2.1.7.12).
sealed partial class BookWriter
{
    const string PivotStorage = "_SX_DB_CUR";

    /// <summary>The most fields the data of a pivot table has in the format, and the most items a field has.</summary>
    const int MostPivotFields = 256, MostPivotItems = 32_500;

    /// <summary>The longest text the data of a pivot table has.</summary>
    const int PivotText = 255;

    /// <summary>The data of pivot tables, as its part says it.</summary>
    sealed class PivotData
    {
        /// <summary>The number the workbook's pivot tables name it by.</summary>
        public readonly int Id;
        public readonly string Part;
        public readonly XElement Root;
        public readonly List<XElement> Fields;

        /// <summary>The items of each field that its records share.</summary>
        public readonly List<PivotValue>[] Shared;

        /// <summary>The items of each field that groups others.</summary>
        public readonly List<PivotValue>[] Groups;

        /// <summary>Whether a field is one of the source; the others group fields or are calculated.</summary>
        public readonly bool[] Own;

        /// <summary>
        /// Which item each of the shared items, and of the groups, of a field has become; null where all are as they were. An
        /// .xlsx may have texts that differ by the case of their letters alone; Excel joins those in an .xls, under the
        /// spelling that comes first, and refuses a file that has both (measured).
        /// </summary>
        readonly int[]?[] joinedShared, joinedGroups;

        public PivotData(int id, string part, XElement root, bool date1904)
        {
            (Id, Part, Root) = (id, part, root);
            Fields = [.. Children(Child(root, "cacheFields"), "cacheField")];
            Own = [.. Fields.Select(f => Flag(f, "databaseField", true) && f.Attribute("formula") == null)];
            Shared = [.. Fields.Select(f => PivotCacheField.ReadItems(Child(f, "sharedItems"), date1904))];
            Groups = [.. Fields.Select(f => PivotCacheField.ReadItems(Child(Child(f, "fieldGroup"), "groupItems"), date1904))];
            (joinedShared, joinedGroups) = ([.. Shared.Select(Join)], [.. Groups.Select(Join)]);
        }

        static int[]? Join(List<PivotValue> items)
        {
            var places = new Dictionary<PivotValue, int>(SameItem.Rule);
            var (moved, kept) = (new int[items.Count], new List<PivotValue>(items.Count));
            for (var i = 0; i < moved.Length; i++)
            {
                moved[i] = kept.Count;
                if (items[i].Kind == PivotValueKind.Text && !places.TryAdd(items[i], kept.Count))
                    moved[i] = places[items[i]];
                else
                    kept.Add(items[i]);
            }
            if (kept.Count == items.Count)
                return null;
            items.Clear();
            items.AddRange(kept);
            return moved;
        }

        /// <summary>The place of a record's item among those that are left.</summary>
        public int Item(int field, int item) => joinedShared[field] is { } moved && (uint)item < (uint)moved.Length ? moved[item] : item;

        /// <summary>Which item each of the items a pivot table shows for a field has become; null where all are as they were.</summary>
        public int[]? Moved(int field) => (uint)field >= (uint)Fields.Count ? null : joinedGroups[field] ?? (Groups[field].Count > 0 ? null : joinedShared[field]);

        public XElement? Source => Child(Root, "cacheSource");

        /// <summary>What kind of source it has, by its number in the format; 0 for one the format does not know.</summary>
        public int Kind => Text(Source, "type") switch { "worksheet" => 1, "external" => 2, "consolidation" => 4, "scenario" => 0x10, _ => 0 };

        /// <summary>The items a pivot table shows for a field: the groups where it groups, else those its records share.</summary>
        public List<PivotValue> Items(int field) => Groups[field].Count > 0 ? Groups[field] : Shared[field];
    }

    /// <summary>Which values are one item: texts that differ only by the case of their letters are, as far as the format has them.</summary>
    sealed class SameItem : IEqualityComparer<PivotValue>
    {
        public static readonly SameItem Rule = new();

        static ReadOnlySpan<char> Kept(in PivotValue value) => value.Text is { } text ? text.AsSpan(0, Math.Min(text.Length, PivotText)) : default;

        public bool Equals(PivotValue a, PivotValue b) =>
            a.Kind == PivotValueKind.Text && b.Kind == PivotValueKind.Text ? Kept(a).Equals(Kept(b), StringComparison.OrdinalIgnoreCase) : a.Equals(b);

        public int GetHashCode(PivotValue value) => value.Kind == PivotValueKind.Text ? string.GetHashCode(Kept(value), StringComparison.OrdinalIgnoreCase) : value.GetHashCode();
    }

    List<PivotData>? pivots;

    /// <summary>
    /// The data of the workbook's pivot tables, in the order of its list. What comes from a server for analysis or the
    /// workbook's data model has no place in the format, nor have more fields or items than it counts: such pivot tables
    /// stay as the cells they show.
    /// </summary>
    List<PivotData> Pivots
    {
        get
        {
            if (pivots != null)
                return pivots;
            pivots = [];
            foreach (var entry in Children(Child(root, "pivotCaches"), "pivotCache"))
            {
                if (Whole(entry, "cacheId") is not { } id || RelationshipId(entry) is not { } name || book.Package.Relationship(book.Part, name) is not { External: false } relationship
                    || Root(relationship.Target) is not { } definition)
                    continue;
                var data = new PivotData(id, relationship.Target, definition, book.Date1904);
                if (data.Kind != 0 && Child(definition, "cacheHierarchies") == null && data.Fields.Count is > 0 and <= MostPivotFields
                    && Array.TrueForAll(data.Shared, s => s.Count <= MostPivotItems) && Array.TrueForAll(data.Groups, g => g.Count <= MostPivotItems))
                    pivots.Add(data);
            }
            return pivots;
        }
    }

    /// <summary>A version of Excel as pivot tables name it: those after 2007 write files of 2007's kind (4).</summary>
    static int PivotVersion(XElement element, string name) => Math.Min(4, Whole(element, name, 0, 255) ?? 0);

    // ------------------------------------------------------------------------------------------------------------
    // What later versions added

    /// <summary>The classes of what later versions say of pivot tables ([MS-XLS] 2.5.260).</summary>
    const int OfView = 0x00, OfCache = 0x03, OfQuery = 0x06, OfRule = 0x0C, OfRuleFilter = 0x0D, OfAutoSort = 0x12, OfField = 0x17, OfFormats = 0x1A, OfFormat = 0x1B, OfFilters = 0x1C, OfFilter = 0x1D;

    /// <summary>What marks the version what follows is from, and the end of a class.</summary>
    const int VersionMark = 0x01, EndMark = 0xFF;

    /// <summary>Begins a record of what later versions added: its class and what it says of it.</summary>
    static BiffWriter Addition(BiffWriter output, int kind, int what) => output.Begin(Rt.SxAddl, Rt.ContinueFrt).U16(Rt.SxAddl).U16(0).U8(kind).U8(what);

    static void Mark(BiffWriter output, int kind, int version) => Addition(output, kind, VersionMark).U8(version).Zeros(5).End();

    static void Closing(BiffWriter output, int kind) => Addition(output, kind, EndMark).Zeros(6).End();

    /// <summary>
    /// A text of what later versions added: its whole length, then what of it stands here, 255 characters at most; the rest
    /// follows in records of the same kind ([MS-XLS] 2.5.257).
    /// </summary>
    static void AdditionText(BiffWriter output, int kind, int what, string text)
    {
        for (var at = 0; at == 0 || at < text.Length; at += PivotText)
        {
            Addition(output, kind, what).I32(at == 0 ? text.Length : 0).U16(0);
            if (text.Length > 0)
                output.Text(text.AsSpan(at, Math.Min(PivotText, text.Length - at)));
            output.End();
        }
    }

    // ------------------------------------------------------------------------------------------------------------
    // Where the data comes from

    /// <summary>The records of the globals for each piece of data ([MS-XLS] 2.2.5.3): its stream, its source, and what later versions added.</summary>
    void PivotCaches()
    {
        for (var i = 0; i < Pivots.Count; i++)
        {
            var data = Pivots[i];
            var root = data.Root;
            output.Record(Rt.SxStreamId, i + 1);
            output.Record(Rt.SxVs, data.Kind);
            string? query = null;
            switch (data.Kind)
            {
                case 1:
                    PivotSource(Child(data.Source, "worksheetSource"), data.Part);
                    break;
                case 2:
                    var connection = Connection(Whole(data.Source, "connectionId"), null, i + 1);
                    Query(output, connection, -1);
                    query = Words(connection, "sourceFile");
                    break;
                case 4:
                    PivotConsolidation(Child(data.Source, "consolidation"), data.Part);
                    break;
            }
            Addition(output, OfCache, 0x00).I32(i + 1).U16(0).End();
            Addition(output, OfCache, 0x02).Zeros(6).I32(Whole(root, "missingItemsLimit") ?? -1).U8(PivotVersion(root, "refreshedVersion")).U8(Whole(root, "minRefreshableVersion", 0, 255) ?? 0)
                .F64(Refreshed(root)).U16(0).End();
            Addition(output, OfCache, 0x18).U8(PivotVersion(root, "createdVersion")).Zeros(5).End();
            Mark(output, OfCache, 2);
            Addition(output, OfCache, 0x41).Zeros(6).End();
            Addition(output, OfCache, 0x34).I32(Flag(root, "enableRefresh", true) ? 1 : 0).U16(0).End();
            Mark(output, OfCache, 0xFF);
            if (query != null)
            {
                // The file the connection was read from.
                if (query.Length > 0)
                    AdditionText(output, OfQuery, 0x05, query);
                Closing(output, OfQuery);
            }
            Closing(output, OfCache);
        }
    }

    double Refreshed(XElement cache) =>
        Number(cache, "refreshedDate") ?? (PivotValue.ParseDate(Text(cache, "refreshedDateIso") ?? "", book.Date1904) is { } day ? day : 0);

    /// <summary>A range or a name the data is read from, of this workbook or another.</summary>
    void PivotSource(XElement? source, string part)
    {
        var target = RelationshipId(source) is { } id ? book.Package.Relationship(part, id)?.Target : null;
        Source(output, Text(source, "ref"), Text(source, "sheet"), Text(source, "name"), target);
    }

    /// <summary>Several ranges put together (data from the wizard's "multiple consolidation ranges"), with the items of up to four pages that tell them apart.</summary>
    void PivotConsolidation(XElement? consolidation, string part)
    {
        var sets = Children(Child(consolidation, "rangeSets"), "rangeSet").ToList();
        var pages = Children(Child(consolidation, "pages"), "page").Take(4).ToList();
        output.Begin(Rt.SxTbl).U16(sets.Count).U16(sets.Count).U16(pages.Count | (Flag(consolidation, "autoPage", true) ? 0x8000 : 0)).End();
        foreach (var set in sets)
            PivotSource(set, part);
        foreach (var set in sets)
        {
            output.Begin(Rt.SxTbpg);
            for (var i = 1; i <= pages.Count; i++)
                output.U16(Whole(set, "i" + i.ToString(CultureInfo.InvariantCulture), 0, 0x7FFF) ?? -1);
            output.End();
        }
        foreach (var page in pages)
        {
            var items = Children(page, "pageItem").ToList();
            output.Record(Rt.SxTbrgiitm, items.Count);
            foreach (var item in items)
                output.Begin(Rt.SxString).Text(PivotName(Text(item, "name"))).End();
        }
    }

    static string PivotName(string? text) => SheetRecords.Cut(XString.Decode(text ?? ""), PivotText);

    // ------------------------------------------------------------------------------------------------------------
    // The data

    void PivotStreams(CompoundStorage root)
    {
        if (Pivots.Count == 0)
            return;
        var storage = root.Add(new CompoundStorage(PivotStorage));
        for (var i = 0; i < Pivots.Count; i++)
        {
            var stream = PivotStream(Pivots[i], i + 1);
            seal?.Encrypt(stream, whole: true);
            storage.Set((i + 1).ToString("X4", CultureInfo.InvariantCulture), stream);
        }
    }

    /// <summary>The records of the source by the items they share, the items each field has, and the fields that group others or are calculated.</summary>
    byte[] PivotStream(PivotData data, int number)
    {
        var stream = new BiffWriter();
        var (root, fields, shared) = (data.Root, data.Fields, data.Shared);
        var saved = Flag(root, "saveData", true);
        var records = saved && Related(data.Part, "pivotCacheRecords") is { } part ? PivotRecords.Read(Bytes(part), fields.Count, book.Date1904, data.Own) : PivotRecords.Empty(fields.Count);
        var count = saved ? records.Count : Whole(root, "recordCount") ?? 0;
        var who = Text(root, "refreshedBy") is { } by ? PivotName(by) : null;
        // The second flag is one Excel sets in every file it writes: what has to be made from the data is made when it is asked for.
        stream.Begin(Rt.SxDb).I32(count).U16(number).U16((saved ? 1 : 0) | 2 | (Flag(root, "refreshOnLoad") ? 4 : 0) | (Flag(root, "optimizeMemory") ? 8 : 0) | (Flag(root, "backgroundQuery") ? 0x10 : 0));
        stream.U16(0).U16(data.Own.Count(o => o)).U16(fields.Count).U16(0).U16(data.Kind).U16(who?.Length ?? 0xFFFF);
        if (who != null)
            stream.Uncounted(who);
        stream.End();
        var calculated = Children(Child(root, "calculatedItems"), "calculatedItem").Select(i => PivotItemFormula(data, i)).Where(f => f != null).ToList();
        stream.Begin(Rt.SxDbEx).F64(Refreshed(root)).I32(calculated.Count).End();
        foreach (var formula in calculated)
            stream.Append(formula);
        // Values a record holds itself beside shared ones of the same field are shared, too, as the format has it.
        var places = new Dictionary<PivotValue, int>?[fields.Count];
        for (var f = 0; f < fields.Count; f++)
        {
            if (!data.Own[f] || shared[f].Count == 0 || !records.Holds(f))
                continue;
            for (var r = 0; r < records.Count; r++)
            {
                if (records.Item(r, f) >= 0)
                    continue;
                if (places[f] == null)
                {
                    places[f] = new(SameItem.Rule);
                    for (var i = 0; i < shared[f].Count; i++)
                        places[f]!.TryAdd(shared[f][i], i);
                }
                var value = records.Value(r, f, shared[f]);
                if (places[f]!.TryAdd(value, shared[f].Count))
                    shared[f].Add(value);
            }
        }
        for (var f = 0; f < fields.Count; f++)
            PivotField(stream, data, f, records);
        if (saved)
        {
            for (var r = 0; r < records.Count; r++)
            {
                var began = false;
                for (var f = 0; f < fields.Count; f++)
                {
                    if (!data.Own[f] || shared[f].Count == 0)
                        continue;
                    if (!began)
                        stream.Begin(Rt.SxDbb);
                    began = true;
                    var item = data.Item(f, records.Item(r, f));
                    if (item < 0 || item >= shared[f].Count)
                        item = places[f]?.GetValueOrDefault(records.Value(r, f, shared[f])) ?? 0;
                    if (shared[f].Count > 255)
                        stream.U16(item);
                    else
                        stream.U8(item);
                }
                if (began)
                    stream.End();
                for (var f = 0; f < fields.Count; f++)
                {
                    if (data.Own[f] && shared[f].Count == 0)
                        PivotItem(stream, records.Value(r, f, shared[f]));
                }
            }
        }
        stream.Record(Rt.Eof);
        return stream.ToArray();
    }

    /// <summary>A field with its items ([MS-XLS] 2.4.283 SXFDB).</summary>
    void PivotField(BiffWriter stream, PivotData data, int f, PivotRecords records)
    {
        var (field, shared, groups) = (data.Fields[f], data.Shared[f], data.Groups[f]);
        var list = Child(field, "sharedItems");
        var group = Child(field, "fieldGroup");
        var range = Child(group, "rangePr");
        var grouped = Children(Child(group, "discretePr"), "x").Select(x => Whole(x, "v", 0, 0xFFFF) ?? 0).ToList();
        if (data.Moved(Whole(group, "base") ?? -1) is { } joined)
            grouped = [.. grouped.Where((_, i) => i >= joined.Length || Array.IndexOf(joined, joined[i]) == i)];
        var formula = Text(field, "formula");
        var parent = Whole(group, "par", 0, 0xFFFE);
        int flags;
        if (formula != null)
            flags = 0x8421;
        else if (!data.Own[f])
            flags = 0x0001 | (parent != null ? 8 : 0) | (range != null ? 0x10 : 0);
        else
        {
            var (numbers, dates) = (Flag(list, "containsNumber"), Flag(list, "containsDate"));
            flags = (shared.Count > 0 ? 1 : 0) | (parent != null ? 8 : 0) | (range != null ? 0x10 : 0) | (numbers ? 0x20 : 0) | (Flag(list, "containsInteger") ? 0x40 : 0)
                | (Flag(list, "containsSemiMixedTypes", true) ? 0x80 : 0) | (numbers || dates ? 0x100 : 0) | (shared.Count > 255 ? 0x200 : 0) | (Flag(list, "containsNonDate", true) ? 0x400 : 0)
                | (dates ? 0x800 : 0) | (shared.Count > 0 && data.Kind != 0x10 ? 0x1000 : 0);
        }
        var different = formula != null ? records.Count : !data.Own[f] ? groups.Count : groups.Count > 0 ? groups.Count : shared.Count > 0 ? shared.Count
            : Enumerable.Range(0, records.Count).Select(r => records.Value(r, f, shared)).Distinct(SameItem.Rule).Count();
        // Of values it keeps no list of Excel counts thirty different ones and says that there are more (measured).
        if (data.Own[f] && formula == null && shared.Count == 0 && groups.Count == 0 && different > 30)
            (different, flags) = (30, flags | 2);
        stream.Begin(Rt.SxFdb).U16(flags).U16(parent ?? 0xFFFF).U16(formula != null ? f : Whole(group, "base", 0, 0xFFFE) ?? 0xFFFF).U16(Math.Min(different, 0xFFFF));
        stream.U16(groups.Count).U16(grouped.Count).U16(shared.Count).Text(PivotName(Text(field, "name"))).End();
        stream.Record(Rt.SxFdbType, Whole(field, "sqlType", short.MinValue, short.MaxValue) ?? 0);
        foreach (var item in groups)
            PivotItem(stream, item);
        if (grouped.Count > 0)
        {
            stream.Begin(Rt.SxIsxoper);
            foreach (var place in grouped)
                stream.U16(place);
            stream.End();
        }
        if (range != null)
        {
            string[] steps = ["range", "seconds", "minutes", "hours", "days", "months", "quarters", "years"];
            var step = Math.Max(0, Array.IndexOf(steps, Text(range, "groupBy") ?? "range"));
            stream.Record(Rt.SxRng, (Flag(range, "autoStart", true) ? 1 : 0) | (Flag(range, "autoEnd", true) ? 2 : 0) | step << 2);
            if (step == 0 && range.Attribute("startDate") == null)
            {
                PivotItem(stream, PivotValue.FromNumber(Number(range, "startNum") ?? 0));
                PivotItem(stream, PivotValue.FromNumber(Number(range, "endNum") ?? 0));
                PivotItem(stream, PivotValue.FromNumber(Number(range, "groupInterval") ?? 1));
            }
            else
            {
                PivotItem(stream, PivotValue.FromDate(PivotValue.ParseDate(Text(range, "startDate") ?? "", book.Date1904) ?? 0));
                PivotItem(stream, PivotValue.FromDate(PivotValue.ParseDate(Text(range, "endDate") ?? "", book.Date1904) ?? 0));
                stream.Record(Rt.SxInt, Whole(range, "groupInterval", 1, short.MaxValue) ?? 1);
            }
        }
        foreach (var item in shared)
            PivotItem(stream, item);
        if (formula != null)
            stream.Append(PivotFieldFormula(data, formula));
    }

    void PivotItem(BiffWriter stream, in PivotValue value)
    {
        switch (value.Kind)
        {
            case PivotValueKind.Number:
                stream.Record(Rt.SxNum, value.Number);
                break;
            case PivotValueKind.Text:
                stream.Begin(Rt.SxString).Text(SheetRecords.Cut(value.Text, PivotText)).End();
                break;
            case PivotValueKind.Logical:
                stream.Record(Rt.SxBool, value.Logical);
                break;
            case PivotValueKind.Error:
                stream.Record(Rt.SxErr, LinkTable.BoolErr(value.Error));
                break;
            case PivotValueKind.Date:
                {
                    // As a sheet counts days, with a 29 February 1900: a day before it the .xlsx names a day earlier (measured).
                    var day = Math.Floor(value.Number);
                    var seconds = (int)Math.Round((value.Number - day) * 86_400);
                    if (seconds >= 86_400)
                        (day, seconds) = (day + 1, 0);
                    var (year, month, date) = DateSerial.ToDate((int)Math.Clamp(day, 0, 2_958_465), book.Date1904);
                    stream.Begin(Rt.SxDtr).U16(year).U16(month).U8(date).U8(seconds / 3600).U8(seconds / 60 % 60).U8(seconds % 60).End();
                    break;
                }
            default:
                stream.Record(Rt.SxNil);
                break;
        }
    }

    // ------------------------------------------------------------------------------------------------------------
    // Formulas of calculated fields and items

    /// <summary>A name in the formula of a calculated field or item: a field, and of it perhaps an item, by its place or by how far it stands from the one the formula is for.</summary>
    readonly record struct PivotTerm(int Field, int Item, bool Placed, bool Relative);

    /// <summary>The formula of a calculated field, which names fields ([MS-XLS] 2.4.286 SxFmla, 2.4.294 SxName).</summary>
    byte[] PivotFieldFormula(PivotData data, string formula)
    {
        var names = new List<PivotTerm>();
        var tokens = PivotTokens(formula, (first, second) =>
        {
            var field = second == null ? PivotFieldOf(data, first) : -1;
            return field < 0 ? null : new PivotTerm(field, -1, false, false);
        }, names);
        var stream = new BiffWriter();
        stream.Begin(Rt.SxFmla).U16(tokens.Length).U16(names.Count).Bytes(tokens).End();
        foreach (var name in names)
            stream.Begin(Rt.SxName).U16(0).U16(name.Field).U16(-1).U16(0).End();
        return stream.ToArray();
    }

    static int PivotFieldOf(PivotData data, string name) => data.Fields.FindIndex(f => string.Equals(XString.Decode(Text(f, "name") ?? ""), name, StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// The formula of a calculated item, which names items: its own field's by their names alone, others with the field
    /// before them; then the rule that says which item it is for ([MS-XLS] 2.4.297 SXPair, 2.4.288 SXFormula).
    /// </summary>
    byte[]? PivotItemFormula(PivotData data, XElement item)
    {
        var area = Child(item, "pivotArea");
        if (Text(item, "formula") is not { } formula || area == null)
            return null;
        // The field the item is one of: the only one its area names. The item seldom names it itself.
        var said = Whole(item, "field", 0, data.Fields.Count - 1);
        var field = said ?? Children(Child(area, "references"), "reference").Select(SheetRecords.ReferenceField).FirstOrDefault(-1);
        if (field < 0 || field >= data.Fields.Count)
            return null;
        var names = new List<PivotTerm>();
        var tokens = PivotTokens(formula, (first, second) =>
        {
            var of = second == null ? field : PivotFieldOf(data, first);
            if (of < 0)
                return null;
            var name = second ?? first;
            // Field[2] is the second item shown, Field[-1] the one before the calculated one.
            if (second != null && int.TryParse(name, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var place) && (name[0] is '+' or '-' || place > 0))
                return new PivotTerm(of, name[0] is '+' or '-' ? place : place - 1, true, name[0] is '+' or '-');
            var at = data.Items(of).FindIndex(v => string.Equals(v.ToCell().ToString(), name, StringComparison.OrdinalIgnoreCase));
            return at < 0 ? null : new PivotTerm(of, at, false, false);
        }, names);
        var stream = new BiffWriter();
        stream.Begin(Rt.SxFmla).U16(tokens.Length).U16(names.Count).Bytes(tokens).End();
        foreach (var name in names)
        {
            stream.Begin(Rt.SxName).U16(0).U16(-1).U16(-1).U16(1).End();
            var made = !name.Placed && Children(Child(data.Fields[name.Field], "sharedItems"), "s").Any() && IsCalculated(data, name.Field, name.Item);
            stream.Begin(Rt.SxPair).U16(name.Field).U16(name.Item).U16(0).U16((made ? 1 : 0) | (name.Placed ? 8 : 0) | (name.Relative ? 0x10 : 0)).End();
        }
        PivotRule(stream, area, [], [], null);
        stream.Begin(Rt.SxFormula).U16(0).U16(said ?? -1).End();
        return stream.ToArray();
    }

    /// <summary>Whether an item of a field is a calculated one.</summary>
    static bool IsCalculated(PivotData data, int field, int item) =>
        Flag((Child(data.Fields[field], "sharedItems")?.Elements() ?? []).ElementAtOrDefault(item), "f");

    static readonly string[] PivotErrors = ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A"];

    /// <summary>
    /// The tokens of such a formula. Names stand bare or in apostrophes, an item with its field as Field[Item]; what names
    /// nothing the data has is #NAME?.
    /// </summary>
    static byte[] PivotTokens(string formula, Func<string, string?, PivotTerm?> find, List<PivotTerm> names)
    {
        formula = XString.Decode(formula).TrimStart('=');
        var text = new StringBuilder();
        var stands = new Dictionary<string, PivotTerm?>();
        for (var i = 0; i < formula.Length;)
        {
            var c = formula[i];
            if (c == '"')
            {
                var end = i + 1;
                while (end < formula.Length && (formula[end] != '"' || end + 1 < formula.Length && formula[end + 1] == '"'))
                    end += formula[end] == '"' ? 2 : 1;
                end = Math.Min(end + 1, formula.Length);
                text.Append(formula, i, end - i);
                i = end;
            }
            else if (c == '\'' || char.IsLetter(c) || c is '_' or '\\')
            {
                var quoted = c == '\'';
                var first = Name(ref i);
                if (!quoted && i < formula.Length && formula[i] == '(')
                {
                    text.Append(first);
                    continue;
                }
                string? second = null;
                if (i < formula.Length && formula[i] == '[')
                {
                    var end = formula.IndexOf(']', i);
                    var inner = i + 1;
                    if (inner < formula.Length && formula[inner] == '\'')
                    {
                        second = Name(ref inner);
                        end = formula.IndexOf(']', inner);
                    }
                    else if (end > i)
                        second = formula[(i + 1)..end].Trim();
                    i = end < 0 ? formula.Length : end + 1;
                }
                if (!quoted && second == null && first.ToUpperInvariant() is "TRUE" or "FALSE")
                {
                    text.Append(first);
                    continue;
                }
                var stand = "_xl_pivot_" + stands.Count.ToString(CultureInfo.InvariantCulture);
                stands[stand] = find(first, second);
                // Blanks before a name stand behind it in the format (measured: 'Sales'/1 with a blank before it is the name,
                // 1, the blank and the division).
                var blanks = text.Length;
                while (blanks > 0 && text[blanks - 1] is ' ' or '\n' or '\r')
                    blanks--;
                text.Insert(blanks, stand);
            }
            else if (char.IsAsciiDigit(c) || c == '.')
            {
                // A number whole, so that the E in it is no name.
                var end = i;
                while (end < formula.Length && (char.IsAsciiLetterOrDigit(formula[end]) || formula[end] == '.' || formula[end] is '+' or '-' && formula[end - 1] is 'e' or 'E'))
                    end++;
                text.Append(formula, i, end - i);
                i = end;
            }
            else
            {
                // An error value whole, too (#N/A).
                var error = c == '#' ? Array.Find(PivotErrors, e => string.CompareOrdinal(formula, i, e, 0, e.Length) == 0) : null;
                text.Append(error ?? c.ToString());
                i += error?.Length ?? 1;
            }
        }
        // Blanks at the end say nothing (measured).
        while (text.Length > 0 && text[^1] is ' ' or '\n' or '\r')
            text.Length--;
        var tables = new PivotNames(stands, names);
        var writer = new TokenWriter(TokenFormat.Xls, tables);
        if (FormulaParser.TryParse(text.ToString(), 0, 0) is not { } parsed || !writer.Write(parsed, 0, 0, TokenPlace.Pivot) || tables.Unknown || writer.Extra.Length > 0)
        {
            names.Clear();
            return [0x1C, 0x1D];
        }
        return writer.Tokens.ToArray();

        string Name(ref int i)
        {
            var name = new StringBuilder();
            if (formula[i] != '\'')
            {
                while (i < formula.Length && (char.IsLetterOrDigit(formula[i]) || formula[i] is '_' or '.' or '\\'))
                    name.Append(formula[i++]);
                return name.ToString();
            }
            for (i++; i < formula.Length; i++)
            {
                if (formula[i] == '\'')
                {
                    if (i + 1 >= formula.Length || formula[i + 1] != '\'')
                        break;
                    i++;
                }
                name.Append(formula[i]);
            }
            i = Math.Min(i + 1, formula.Length);
            return name.ToString();
        }
    }

    /// <summary>What the formula of a pivot table names: fields or items, by their stand-ins, and nothing of the workbook.</summary>
    sealed class PivotNames(Dictionary<string, PivotTerm?> stands, List<PivotTerm> names) : TokenTables
    {
        /// <summary>Whether the formula names what the table has not or its formulas cannot use.</summary>
        public bool Unknown { get; private set; }

        /// <summary>A field or item has one number however often it is named (measured).</summary>
        public override int Name(string name, bool called)
        {
            if (called || !stands.TryGetValue(name, out var found) || found is not { } term)
            {
                Unknown = true;
                return 0;
            }
            var at = names.IndexOf(term);
            if (at < 0)
            {
                at = names.Count;
                names.Add(term);
            }
            return at;
        }

        (int, int) None()
        {
            Unknown = true;
            return (0, 0);
        }

        public override int OwnSheet => None().Item1;
        public override int LostSheet => None().Item1;
        public override int Sheet(Worksheet sheet) => None().Item1;
        public override int Sheets(SheetPrefix prefix) => None().Item1;
        public override (int Sheets, int Name) Name(SheetPrefix prefix, string name, bool called) => None();
        public override (int Sheets, int Name) AddIn(string function) => None();
        public override Table? Table(string? name, int row, int column) => null;
        public override uint Number(Table table) => 0;
        public override bool Several(Node part, int row, int column) => false;
        public override bool MakesFunction(string name) => false;
    }
}
