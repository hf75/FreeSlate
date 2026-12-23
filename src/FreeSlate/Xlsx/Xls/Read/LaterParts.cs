using System.Buffers.Binary;
using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// What an .xls file holds for single features, in records of their own and in streams beside the workbook's: its
/// properties, tables and their styles, scenarios, custom views, consolidations, connections with the ranges they fill,
/// XML, pivot tables. The package with the cells, formats and windows is made first (see <see cref="XlsxParts"/>); here
/// the parts of these features are added to it, and the sheets and the workbook's part get the elements that name them. A
/// piece that is damaged is left out, the rest of the file is read.
/// </summary>
sealed partial class LaterParts
{
    static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const string Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    static readonly XNamespace Relations = Office;
    const string BookPart = "/xl/workbook.xml";

    /// <summary>What the content types of the format's own parts begin with.</summary>
    const string ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.";

    readonly XlsBook book;
    readonly XlsxParts parts;
    readonly byte[] before;
    readonly OpcPackage package;
    readonly byte[] stream;
    readonly CompoundStorage file;

    /// <summary>The records of the workbook itself.</summary>
    readonly List<BiffRecord> globals;

    /// <summary>The records of the sheets by the places they begin at: a damaged file may name one twice.</summary>
    readonly Dictionary<int, List<BiffRecord>> sections = [];

    /// <summary>Reads formulas with the numbers the package gives other workbooks.</summary>
    FormulaDecoder Decoder => parts.Formulas;

    LaterParts(XlsBook book, XlsxParts parts, byte[] before, OpcPackage package, byte[] stream, CompoundStorage file)
    {
        (this.book, this.parts, this.before, this.package, this.stream, this.file) = (book, parts, before, package, stream, file);
        globals = Section(0);
    }

    /// <summary>The package of a workbook with everything the file says beside its cells and formats.</summary>
    /// <param name="book">The workbook as its records gave it.</param>
    /// <param name="parts">What made a package of its cells and formats.</param>
    /// <param name="package">That package.</param>
    /// <exception cref="InvalidDataException">The package is no XML: a damaged file has names with characters no text can have.</exception>
    public static byte[] Add(XlsBook book, XlsxParts parts, byte[] package)
    {
        if (book.Records is not { } stream || book.File is not { } file)
            return package;
        using var opened = OpcPackage.Open(package);
        try
        {
            new LaterParts(book, parts, package, opened, stream, file).All();
        }
        catch (System.Xml.XmlException e)
        {
            throw new InvalidDataException("The workbook stream is damaged: names in it hold characters no text can have.", e);
        }
        if (opened.Changes.Replaced.Count == 0)
            return package;
        using var output = new MemoryStream(package.Length + 0x1000);
        opened.Save(output);
        return output.ToArray();
    }

    void All()
    {
        Try(SheetNumbers);
        Try(Formats);
        Try(Properties);
        Try(Sharing);
        Try(Views);
        Try(PivotData);
        var sheets = new List<SheetRecords>();
        foreach (var (name, part) in PartsOfSheets())
        {
            var index = book.Sheets.FindIndex(s => s.Name == name);
            if (index >= 0 && part.StartsWith("/xl/worksheets/", StringComparison.Ordinal))
                sheets.Add(new SheetRecords(this, index, part, Section(book.Sheets[index].Offset)));
        }
        // What fetches data is known before the sheets are written: they name its number.
        Connections(sheets);
        // The data of pivot tables name their connections, the tables the parts of their data.
        Try(PivotCaches);
        Try(Servers);
        Try(XmlMaps);
        Try(CustomXml);
        Try(WebPages);
        foreach (var sheet in sheets)
            sheet.All();
        Save();
    }

    /// <summary>Reads a piece of the file; what is damaged is left out.</summary>
    static void Try(Action piece)
    {
        try
        {
            piece();
        }
        catch (Exception e) when (e is InvalidDataException or FormatException or OverflowException or System.Xml.XmlException)
        {
        }
    }

    // ------------------------------------------------------------------------------------------------------------
    // Records

    /// <summary>
    /// The records from a BOF to its EOF without those of the cells and those of charts inside, each with what goes on in
    /// others behind it. The records that go on in ContinueFrt12 records stay apart: some have a thing of its own in each.
    /// </summary>
    List<BiffRecord> Section(int offset)
    {
        if (sections.TryGetValue(offset, out var list))
            return list;
        sections[offset] = list = [];
        var (at, depth) = (offset, 0);
        while (at >= 0 && at + 4 <= stream.Length)
        {
            var type = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at));
            var next = at + 4 + BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at + 2));
            if (next > stream.Length)
                break;
            if (type == Rt.Bof)
                depth++;
            else if (type == Rt.Eof && --depth <= 0)
                break;
            else if (depth == 1 && !OfCells(type))
            {
                list.Add(Record(stream, ref at));
                continue;
            }
            at = next;
        }
        return list;
    }

    static bool OfCells(ushort type) =>
        type is Rt.Number or Rt.LabelSst or Rt.Rk or Rt.MulRk or Rt.Blank or Rt.MulBlank or Rt.BoolErr or Rt.Formula or Rt.Label or Rt.Rstring or Rt.Row or Rt.String or Rt.ShrFmla or Rt.Array or Rt.Table or Rt.DbCell or Rt.Index or Rt.Sst or Rt.ExtSst or Rt.Continue or Rt.MsoDrawing or Rt.Obj or Rt.TxO;

    /// <summary>The record at a place with the data its Continue records add; the place moves behind them.</summary>
    static BiffRecord Record(byte[] data, ref int at)
    {
        var type = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(at));
        var (first, size) = (at + 4, (int)BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(at + 2)));
        size = Math.Min(size, data.Length - first);
        var record = new BiffRecord { Type = type, Offset = at };
        at = first + size;
        if (Continued(data, at) == 0)
        {
            record.Set(data, first, size, null);
            return record;
        }
        var joined = new MemoryStream(size * 2);
        joined.Write(data, first, size);
        var breaks = new List<int>();
        while (Continued(data, at) is > 0 and var head)
        {
            var end = Math.Min(data.Length, at + 4 + BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(at + 2)));
            // Only in the records of Excel 97 a text that goes on in the next says anew how its characters are stored.
            if (head == 4)
                breaks.Add((int)joined.Length);
            var from = Math.Min(at + head, end);
            joined.Write(data, from, end - from);
            at = end;
        }
        record.Set(joined.GetBuffer(), 0, (int)joined.Length, [.. breaks]);
        return record;
    }

    /// <summary>How far into a record its data begins where the record goes on with the one before it; 0 where it does not.</summary>
    static int Continued(byte[] data, int at) => at + 4 > data.Length ? 0 : BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(at)) switch
    {
        Rt.Continue => 4,
        Rt.ContinueFrt => 8,
        Rt.ContinueFrt11 => 16,
        _ => 0,
    };

    /// <summary>A record with the data of the ContinueFrt12 records behind it; the place moves to the last of them.</summary>
    static BiffRecord Whole(List<BiffRecord> records, ref int at)
    {
        var record = records[at];
        record.Position = 0;
        if (at + 1 >= records.Count || records[at + 1].Type != Rt.ContinueFrt12)
            return record;
        var joined = new MemoryStream();
        joined.Write(record.Span);
        for (; at + 1 < records.Count && records[at + 1].Type == Rt.ContinueFrt12; at++)
        {
            var more = records[at + 1].Span;
            joined.Write(more[Math.Min(12, more.Length)..]);
        }
        var whole = new BiffRecord { Type = record.Type, Offset = record.Offset };
        whole.Set(joined.GetBuffer(), 0, (int)joined.Length, null);
        return whole;
    }

    // ------------------------------------------------------------------------------------------------------------
    // The package

    XDocument? workbook;
    bool changed;

    /// <summary>The root of the workbook's part; who changes it says so.</summary>
    XElement Workbook => (workbook ??= package.ReadXml(BookPart)).Root!;

    static readonly string[] WorkbookOrder =
    [
        "fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets", "functionGroups", "externalReferences", "definedNames", "calcPr", "oleSize",
        "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst",
    ];

    /// <summary>The names of the sheets in their order with the part of each.</summary>
    List<(string Name, string Part)> PartsOfSheets()
    {
        var list = new List<(string, string)>();
        foreach (var sheet in Workbook.Element(Main + "sheets")?.Elements() ?? [])
        {
            if ((string?)sheet.Attribute(Relations + "id") is { } id && package.Relationship(BookPart, id) is { } relationship)
                list.Add(((string?)sheet.Attribute("name") ?? "", relationship.Target));
        }
        return list;
    }

    /// <summary>Puts an element among those of a root where the schema has it: behind the last of those that come before it or are like it.</summary>
    static void Put(XElement root, XElement element, string[] order)
    {
        // What stands in two ways for older and newer programs (mc:AlternateContent) has the place of what it is about.
        int Place(XElement e) => Array.IndexOf(order, e.Name.LocalName == "AlternateContent" ? e.Elements().Elements().FirstOrDefault()?.Name.LocalName : e.Name.LocalName);
        var place = Place(element);
        var before = root.Elements().LastOrDefault(e => Place(e) is var at && at >= 0 && at <= place);
        if (before != null)
            before.AddAfterSelf(element);
        else
            root.AddFirst(element);
    }

    void Save()
    {
        if (changed)
            package.Replace(BookPart, PackageParts.Bytes(workbook!));
        if (styles != null)
            package.Replace(StylesPart, PackageParts.Bytes(styles));
    }

    /// <summary>An element of the format with those of the attributes that have a value.</summary>
    static XElement Element(string name, params ReadOnlySpan<(string Name, object? Value)> attributes)
    {
        var element = new XElement(Main + name);
        foreach (var (attribute, value) in attributes)
        {
            if (value != null)
                element.SetAttributeValue(attribute, Said(value));
        }
        return element;
    }

    /// <summary>An element with more in it.</summary>
    static XElement With(XElement element, params object?[] content)
    {
        element.Add(content);
        return element;
    }

    /// <summary>A value as the attributes of the markup say it: with line ends written out, as Excel has them there (it does not take a table with others).</summary>
    static string Said(object value) => value switch
    {
        bool flag => flag ? "1" : "0",
        double number => number.ToString("R", CultureInfo.InvariantCulture),
        IFormattable number => number.ToString(null, CultureInfo.InvariantCulture),
        _ => XString.Encode(value.ToString() ?? "").Replace("\n", "_x000a_").Replace("\r", "_x000d_").Replace("\t", "_x0009_"),
    };

    /// <summary>What a bit says where it is not what the format takes for granted; else nothing.</summary>
    static object? Bit(long flags, long bit, bool usual = false) => (flags & bit) != 0 != usual ? !usual : null;

    /// <summary>What a bit says that takes something away: "no" where it is set, else nothing.</summary>
    static object? Off(long flags, long bit) => (flags & bit) != 0 ? false : null;

    /// <summary>A number unless it is the usual one, which goes without saying.</summary>
    static object? Unless(int value, int usual) => value == usual ? null : value;

    /// <summary>A text unless it is empty.</summary>
    static string? Given(string? text) => text is { Length: > 0 } ? text : null;

    static byte[] Bytes(XElement root) => PackageParts.Bytes(new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), root));

    // ------------------------------------------------------------------------------------------------------------
    // Sheets

    /// <summary>The records of one sheet, and its part, whose elements around the cells are read and changed only where the records ask for it.</summary>
    sealed partial class SheetRecords(LaterParts owner, int index, string part, List<BiffRecord> records)
    {
        XElement? root;
        byte[] cells = [];

        /// <summary>The sheet as the records gave it.</summary>
        XlsSheet Sheet => owner.book.Sheets[index];

        public void All()
        {
            Try(Scenarios);
            Try(Consolidation);
            Try(CustomViews);
            Try(Watches);
            Try(WebPages);
            Try(Tables);
            Try(QueryTables);
            Try(PivotTables);
            Save();
        }

        /// <summary>Names the address of another workbook; gives the relationship's id.</summary>
        string Outside(string kind, string target) => Editing.RangeEditor.AddRelationship(owner.package, part, Office + "/" + kind, target, external: true);

        /// <summary>The root of the sheet's part, whose cells are left aside.</summary>
        XElement Root
        {
            get
            {
                if (root != null)
                    return root;
                var bytes = owner.package.ReadBytes(part);
                var (from, to) = Cells(bytes);
                cells = bytes[from..to];
                using var stream = new MemoryStream([.. bytes.AsSpan(0, from), .. "<sheetData/>"u8, .. bytes.AsSpan(to)], false);
                return root = XDocument.Load(stream, LoadOptions.PreserveWhitespace).Root!;
            }
        }

        /// <summary>Where the cells begin and end in a part.</summary>
        static (int From, int To) Cells(ReadOnlySpan<byte> bytes)
        {
            var from = bytes.IndexOf("<sheetData"u8);
            if (from < 0)
                throw new InvalidDataException("The sheet has no cells.");
            var to = bytes.LastIndexOf("</sheetData>"u8);
            return (from, to >= 0 ? to + "</sheetData>"u8.Length : from + bytes[from..].IndexOf((byte)'>') + 1);
        }

        void Save()
        {
            if (root == null)
                return;
            var bytes = Bytes(root);
            root = null;
            var (from, to) = Cells(bytes);
            owner.package.Replace(part, [.. bytes.AsSpan(0, from), .. cells, .. bytes.AsSpan(to)]);
        }

        static readonly string[] Order =
        [
            "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios", "autoFilter", "sortState",
            "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup",
            "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF", "picture",
            "oleObjects", "controls", "webPublishItems", "tableParts", "extLst",
        ];

        void Put(XElement element) => LaterParts.Put(Root, element, Order);

        /// <summary>Adds a part the sheet names; gives the relationship's id.</summary>
        string Add(string name, XElement content, string kind, string type) => Editing.SheetParts.Add(owner.package, part, name, Bytes(content), Office + "/" + kind, ContentType + type + "+xml");
    }
}
