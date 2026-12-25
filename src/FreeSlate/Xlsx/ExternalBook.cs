using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx;

/// <summary>
/// Another workbook formulas refer to ([1]Sheet1!A1), as the file knows it: where it lies, its sheets' names, and the
/// values its cells had when they were brought over last. The engine does not open the other workbook; formulas calculate
/// with the values kept, as Excel does while the other workbook is closed.
/// </summary>
sealed class ExternalBook
{
    static readonly XNamespace Alternate = "http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021";
    static readonly XNamespace Compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    static readonly XNamespace Extended = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

    /// <summary>A workbook, or something else a formula takes values from as they change.</summary>
    public LinkSourceKind Kind;

    /// <summary>Where the workbook lies, as the file has it: an address (file:///, https://) or a path beside this workbook's.</summary>
    public LinkWays Ways = new("");

    public string Address => Ways.Target;

    /// <summary>The program an object of another file belongs to (Word.Document.12), or the one a DDE link asks; empty for a workbook.</summary>
    public string Program = "";

    /// <summary>What the program of a DDE link is asked about.</summary>
    public string About = "";

    /// <summary>What formulas want of the program of a DDE link, each with the values kept of it; null where there are none.</summary>
    public readonly List<(string Name, Value? Values)> Items = [];

    /// <summary>Has the link ask a program about something, of which nothing is kept yet.</summary>
    public void Ask(string program, string about)
    {
        (Kind, Program, About, Ways) = (LinkSourceKind.Dde, program, about, new(program + "|" + about));
        Items.Clear();
    }

    /// <summary>The values kept of an item of a DDE link.</summary>
    public Value? Item(string name) => Items.Find(i => string.Equals(i.Name, name, StringComparison.OrdinalIgnoreCase)).Values;

    /// <summary>
    /// What the relationship to the workbook says of it, where that is not that it simply lies there: Microsoft's types for a
    /// file that could not be found and for folders of Excel's own (…/xlPathMissing, …/xlLibrary, …/xlStartup, …/xlAlternateStartup).
    /// </summary>
    public string? PathType;

    /// <summary>Whether the path is one of an own folder of Excel's, or none: the name alone is known then.</summary>
    public bool Elsewhere => PathType != null;

    /// <summary>The workbook could not be opened when its values were asked for last.</summary>
    public bool Missing;

    /// <summary>Formulas ask for a sheet it did not have when its values were brought over last.</summary>
    public bool Lacks;

    /// <summary>The namespace of the attributes that name relationships in this part; null for one that is in no file yet.</summary>
    public XNamespace? Relations;

    /// <summary>The names of its sheets in their order, behind them those formulas ask for that it does not have.</summary>
    public readonly List<string> Sheets = [];

    /// <summary>The other workbook's names: the formula each stands for, and the sheet it belongs to (-1 for the workbook's).</summary>
    public readonly List<(string Name, int Sheet, string? Formula)> Names = [];

    /// <summary>The part of this workbook's file, and the id of the relationship that names it; null for a link that is in no file yet.</summary>
    public string? Part, Id;

    /// <summary>Whether the part has to be written anew, and whether anything changed since the workbook was opened.</summary>
    public bool Changed, Touched;

    /// <summary>Whether the link came in since the workbook was opened.</summary>
    public bool New;

    /// <summary>The values were brought over since the workbook was opened.</summary>
    public bool Updated;

    // The kept values as the sheets of a workbook of their own, so that references to them are references like any others;
    // those of the sheets the file keeps nothing of are null (see Without).
    readonly List<Worksheet?> held = [];
    Workbook? holder;

    // The sheets nothing is kept of, by their names, with the ranges of them that were read.
    readonly Dictionary<string, (Worksheet Sheet, HashSet<RangeRef> Read)> lost = new(StringComparer.OrdinalIgnoreCase);

    // What was brought over since the workbook was opened: a cell there without a value is known to be empty.
    readonly List<(int Sheet, RangeRef Range)> taken = [];

    /// <summary>What is known of a link beside what its part says: how it came in and what happened to it since the workbook was opened.</summary>
    public sealed record Story(bool New, bool Touched, bool Updated, bool Missing, bool Lacks, (int Sheet, RangeRef Range)[] Taken);

    /// <summary>The link's story, kept with a state of the workbook; null where there is none to tell.</summary>
    public Story? Tell() => New || Touched || Updated || Missing || Lacks ? new Story(New, Touched, Updated, Missing, Lacks, [.. taken]) : null;

    /// <summary>The link was read anew from the part it had in a state of the workbook, to which this story belongs.</summary>
    public void Recall(Story story)
    {
        (New, Touched, Updated, Missing, Lacks) = (story.New, story.Touched, story.Updated, story.Missing, story.Lacks);
        taken.AddRange(story.Taken);
    }

    /// <summary>The link with what is known of it for another workbook, in whose file it is not yet.</summary>
    public ExternalBook Moved()
    {
        var made = new ExternalBook { Kind = Kind, Ways = Ways, PathType = PathType, Missing = Missing, Lacks = Lacks, New = true, Changed = true, Touched = true, Updated = Updated, holder = holder };
        made.Sheets.AddRange(Sheets);
        made.Names.AddRange(Names);
        made.held.AddRange(held);
        made.taken.AddRange(taken);
        return made;
    }

    public int SheetIndex(string name) => Sheets.FindIndex(s => string.Equals(s, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>The kept cells of a sheet by its number; null where nothing of it is kept.</summary>
    public Worksheet? Held(int sheet) => (uint)sheet < (uint)held.Count ? held[sheet] : null;

    /// <summary>
    /// The sheet's cells to be filled, empty at first. The holder has a sheet for each name, in their order: a range of
    /// sheets goes from one to another there.
    /// </summary>
    public Worksheet Hold(int sheet)
    {
        holder ??= Workbook.Holder();
        while (holder.Sheets.Count < Sheets.Count)
        {
            holder.Hold(Sheets[holder.Sheets.Count]);
            held.Add(null);
        }
        return held[sheet] ??= holder.Sheets[sheet];
    }

    /// <summary>
    /// A sheet the file keeps nothing of or does not know: each cell of it is #REF!, but its ranges are ranges (measured:
    /// ROW, COLUMNS, AREAS and ISREF say of one what they say of any other, COUNTA counts each cell, INDEX finds the cell).
    /// The cells of a range are made when it is asked for, those of its first rows where there are very many.
    /// </summary>
    public Worksheet Without(string sheet, RangeRef range)
    {
        if (!lost.TryGetValue(sheet, out var known))
        {
            var alone = Workbook.Holder();
            alone.Hold(sheet);
            lost.Add(sheet, known = (alone.Sheets[0], []));
        }
        var cells = known.Sheet.Cells;
        if (range.IsSingleCell)
            cells.Ensure(range.Row, range.Column).SetValue(CellValue.From(CellError.Reference));
        else if (known.Read.Add(range))
        {
            const int most = 1 << 16;
            var last = Math.Min(range.LastRow, range.Row + Math.Max(1, most / range.Columns) - 1);
            for (var r = range.Row; r <= last; r++)
            {
                for (var c = range.Column; c <= range.LastColumn; c++)
                    cells.Ensure(r, c).SetValue(CellValue.From(CellError.Reference));
            }
        }
        return known.Sheet;
    }

    /// <summary>A sheet formulas ask for: its number, at the end where the workbook is not known to have it.</summary>
    public int Ask(string sheet)
    {
        if (SheetIndex(sheet) is >= 0 and var index)
            return index;
        Sheets.Add(sheet);
        return Sheets.Count - 1;
    }

    /// <summary>Whether the values of a range are known: they were brought over, or the file has one for the cell.</summary>
    public bool Knows(int sheet, RangeRef range)
    {
        foreach (var (of, area) in taken)
        {
            if (of == sheet && area.Contains(range.Row, range.Column) && area.Contains(range.LastRow, range.LastColumn))
                return true;
        }
        return range.IsSingleCell && Held(sheet) is { } known && !known[range.Row, range.Column].IsEmpty;
    }

    /// <summary>Brings over the values of a range from the workbook itself; nothing where that has no such sheet.</summary>
    public void Take(Workbook opened, string name, RangeRef range)
    {
        var number = Ask(name);
        if (opened.Sheet(name) is not { HasCells: true } sheet)
        {
            Lacks = true;
            return;
        }
        sheet.Load();
        var cells = Hold(number).Cells;
        for (var r = range.Row; r <= Math.Min(range.LastRow, sheet.Cells.RowCount - 1); r++)
        {
            if (sheet.Cells.Row(r) is not { Count: > 0 } row)
                continue;
            var at = row.Find(range.Column);
            for (var i = at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn; i++)
            {
                int column = row.Cells[i].Column;
                if (sheet[r, column] is { IsEmpty: false } value)
                    cells.Ensure(r, column).SetValue(value);
            }
        }
        taken.Add((number, range));
    }

    /// <summary>
    /// Brings over a name of the workbook itself with the cells it stands for. One that stands for something else is kept as
    /// #REF!, as Excel writes it; one that is not there without what it stands for: formulas show #NAME?.
    /// </summary>
    public void Take(Workbook opened, string name, Worksheet? owner)
    {
        var sheet = owner == null ? -1 : Ask(owner.Name);
        Names.RemoveAll(n => n.Sheet == sheet && string.Equals(n.Name, name, StringComparison.OrdinalIgnoreCase));
        if (opened.Names.FirstOrDefault(n => n.Sheet == owner && string.Equals(n.Name, name, StringComparison.OrdinalIgnoreCase)) is not { } known)
        {
            Names.Add((name, sheet, null));
            return;
        }
        if (ExternalLinks.Range(known.Text) is not { Sheet: { } prefix } reference)
        {
            Names.Add((known.Name, sheet, "#REF!"));
            return;
        }
        // Excel writes the sheet's name between apostrophes whatever it is: ='One'!$A$1:$A$3.
        var cells = known.Text[(known.Text.LastIndexOf('!') + 1)..];
        Names.Add((known.Name, sheet, "='" + (prefix.First + (prefix.Last == null ? "" : ":" + prefix.Last)).Replace("'", "''") + "'!" + cells));
        var (first, last) = (Ask(prefix.First!), Ask(prefix.Last ?? prefix.First!));
        for (var i = Math.Min(first, last); i <= Math.Max(first, last); i++)
            Take(opened, Sheets[i], reference.Resolve(0, 0));
    }

    // ----------------------------------------------------------------------------------------------------------
    // Reading

    public static ExternalBook Read(Workbook book, string part, string id)
    {
        var result = new ExternalBook { Part = part, Id = id };
        XElement root;
        try
        {
            root = book.Package.ReadXml(part).Root!;
        }
        catch (System.Xml.XmlException)
        {
            return result;
        }
        var main = root.Name.Namespace;
        if (root.Element(main + "externalBook") is not { } external)
        {
            // Values another program gives while both run (DDE), or an object of another program.
            if (root.Element(main + "ddeLink") is { } dde)
            {
                (result.Program, result.About) = (XString.Decode((string?)dde.Attribute("ddeService") ?? ""), XString.Decode((string?)dde.Attribute("ddeTopic") ?? ""));
                (result.Kind, result.Ways) = (LinkSourceKind.Dde, new(result.Program + "|" + result.About));
                foreach (var item in dde.Elements(main + "ddeItems").Elements(main + "ddeItem"))
                    result.Items.Add((XString.Decode((string?)item.Attribute("name") ?? ""), DdeValues(item.Element(main + "values"))));
            }
            else if (root.Element(main + "oleLink") is { } ole)
            {
                result.Program = (string?)ole.Attribute("progId") ?? "";
                (result.Kind, result.Ways) = (LinkSourceKind.Ole, new(Path(book, part, ole)?.Target ?? result.Program));
            }
            return result;
        }
        result.Relations = external.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Name.Namespace;
        if (Path(book, part, external) is { } path)
        {
            result.Ways = new(path.Target);
            if (!path.Is("externalLinkPath"))
                (result.PathType, result.Missing) = (path.Type, path.Type.EndsWith("/xlPathMissing", StringComparison.Ordinal));
        }
        if (external.Elements().FirstOrDefault(e => e.Name.LocalName == "alternateUrls") is { } others)
        {
            string? Way(string kind) => others.Elements().FirstOrDefault(e => e.Name.LocalName == kind) is { } way ? Path(book, part, way)?.Target : null;
            result.Ways = result.Ways with { Whole = Way("absoluteUrl"), Near = Way("relativeUrl") };
        }
        foreach (var sheet in external.Element(main + "sheetNames")?.Elements(main + "sheetName") ?? [])
            result.Sheets.Add(XString.Decode((string?)sheet.Attribute("val") ?? ""));
        foreach (var name in external.Element(main + "definedNames")?.Elements(main + "definedName") ?? [])
        {
            if ((string?)name.Attribute("name") is { } text)
                result.Names.Add((text, (string?)name.Attribute("sheetId") is { } s && int.TryParse(s, NumberStyles.None, CultureInfo.InvariantCulture, out var sheetId) ? sheetId : -1, (string?)name.Attribute("refersTo")));
        }
        foreach (var data in external.Element(main + "sheetDataSet")?.Elements(main + "sheetData") ?? [])
        {
            if (!int.TryParse((string?)data.Attribute("sheetId"), NumberStyles.None, CultureInfo.InvariantCulture, out var sheetId) || sheetId >= result.Sheets.Count)
                continue;
            // One that could not be read when the values were last brought over is a sheet of nothing but #REF!, unless
            // values of it were kept before (measured: 7 of a sheet marked so is 7).
            if ((string?)data.Attribute("refreshError") is "1" or "true" && !data.HasElements)
            {
                result.Lacks = true;
                continue;
            }
            var cells = result.Hold(sheetId).Cells;
            foreach (var cell in data.Elements(main + "row").Elements(main + "cell"))
            {
                if ((string?)cell.Attribute("r") is not { } at || !CellRef.TryParse(at, out var place) || cell.Element(main + "v") is not { } v)
                    continue;
                cells.Ensure(place.Row, place.Column).SetValue(((string?)cell.Attribute("t") ?? "n") switch
                {
                    "b" => CellValue.From(v.Value is "1" or "true"),
                    "e" => CellErrors.TryParse(v.Value, out var error) ? CellValue.From(error) : CellValue.From(CellError.Value),
                    "str" or "s" or "inlineStr" => CellValue.From(XString.Decode(v.Value)),
                    _ => double.TryParse(v.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? CellValue.From(number) : CellValue.From(XString.Decode(v.Value)),
                });
            }
        }
        return result;
    }

    /// <summary>The values a file keeps of an item of a DDE link: one, or as many as it says, row by row.</summary>
    static Value? DdeValues(XElement? values)
    {
        if (values == null)
            return null;
        var kept = values.Elements(values.Name.Namespace + "value").Select(v => (Type: (string?)v.Attribute("t") ?? "n", Text: v.Elements().FirstOrDefault(e => e.Name.LocalName == "val")?.Value ?? ""))
            .Select(v => v.Type switch
            {
                "nil" => Value.Empty,
                "b" => Value.Of(v.Text is "1" or "true"),
                "e" => Value.Fail(CellErrors.TryParse(v.Text, out var error) ? error : CellError.Value),
                "str" => Value.Of(XString.Decode(v.Text)),
                _ => double.TryParse(v.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? Value.Of(number) : Value.Of(XString.Decode(v.Text)),
            }).ToList();
        int Count(string name) => int.TryParse((string?)values.Attribute(name), NumberStyles.None, CultureInfo.InvariantCulture, out var count) ? count : 1;
        var (rows, columns) = (Count("rows"), Count("cols"));
        if (kept.Count == 0 || rows < 1 || columns < 1 || (long)rows * columns != kept.Count)
            return kept.Count > 0 ? kept[0] : (Value?)null;
        if (kept.Count == 1)
            return kept[0];
        var array = new ArrayValue(rows, columns);
        for (var i = 0; i < kept.Count; i++)
            array[i / columns, i % columns] = kept[i];
        return Value.Of(array);
    }

    /// <summary>The relationship an element names, else the only one the part has to something outside.</summary>
    static Opc.Relationship? Path(Workbook book, string part, XElement element)
    {
        var id = element.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Value;
        return id == null ? book.Package.Relationships(part).FirstOrDefault(r => r.External) : book.Package.Relationship(part, id);
    }

    // ----------------------------------------------------------------------------------------------------------
    // Writing

    /// <summary>
    /// The part of a DDE link as Excel writes it (measured): the program, what it is asked about, and the items formulas want in the order of
    /// their names, with one of Excel's own among them; what else a file says of an item stays.
    /// </summary>
    public XDocument ProgramMarkup(XNamespace main, XDocument? had)
    {
        var known = had?.Root?.Elements().FirstOrDefault(e => e.Name.LocalName == "ddeLink")?.Descendants().Where(e => e.Name.LocalName == "ddeItem").ToList() ?? [];
        var items = Items.Select(i => (i.Name, Item: known.Find(e => string.Equals(XString.Decode((string?)e.Attribute("name") ?? ""), i.Name, StringComparison.OrdinalIgnoreCase)) is { } said
            ? new XElement(main + "ddeItem", said.Attributes()) : new XElement(main + "ddeItem", new XAttribute("name", XString.Encode(i.Name)), new XAttribute("advise", 1)), i.Values)).ToList();
        if (!Items.Exists(i => i.Name == DocumentName))
            items.Add((DocumentName, new XElement(main + "ddeItem", new XAttribute("name", DocumentName), new XAttribute("ole", 1), new XAttribute("advise", 1)), null));
        foreach (var (_, item, values) in items)
        {
            if (values is { } kept)
                item.Add(Kept(main, kept));
        }
        return new XDocument(new XElement(main + "externalLink", new XElement(main + "ddeLink", new XAttribute("ddeService", XString.Encode(Program)), new XAttribute("ddeTopic", XString.Encode(About)),
            new XElement(main + "ddeItems", items.OrderBy(i => i.Name, StringComparer.OrdinalIgnoreCase).Select(i => i.Item)))));
    }

    const string DocumentName = "StdDocumentName";

    static XElement Kept(XNamespace main, Value value)
    {
        var array = value.IsArray ? value.Array : null;
        var (rows, columns) = (array?.Rows ?? 1, array?.Columns ?? 1);
        var values = new XElement(main + "values", rows == 1 ? null : new XAttribute("rows", rows), columns == 1 ? null : new XAttribute("cols", columns));
        for (var i = 0; i < rows * columns; i++)
        {
            var cell = (array == null ? value : array[i / columns, i % columns]).ToCell();
            var (type, text) = cell.Kind switch
            {
                ValueKind.Empty => ("nil", ""),
                ValueKind.Number => (null, cell.Number.ToString("R", CultureInfo.InvariantCulture)),
                ValueKind.Logical => ("b", cell.Number == 0 ? "0" : "1"),
                ValueKind.Error => ("e", cell.Error.Stored()),
                _ => ("str", XString.Encode(cell.Text)),
            };
            values.Add(new XElement(main + "value", type == null ? null : new XAttribute("t", type), new XElement(main + "val", text)));
        }
        return values;
    }

    /// <summary>
    /// The part as Excel writes it: the names of all sheets, the names of ranges formulas use, and of each sheet formulas
    /// refer to the cells with a value (measured: those formulas read, no others, also when the formula is another one by
    /// now, until the values are brought over anew; a sheet the other workbook does not have is marked by refreshError; a
    /// workbook that keeps no values of others writes none of this). Without uses such a sheet is left out.
    /// </summary>
    public XDocument Markup(XNamespace main, XNamespace relationships, LinkUse? use, bool values)
    {
        var book = new XElement(main + "externalBook", new XAttribute(XNamespace.Xmlns + "r", relationships), new XAttribute(relationships + "id", "rId1"));
        if (Alternates(relationships, Ways) is { } ways)
            book.Add(ways);
        if (Sheets.Count > 0)
            book.Add(new XElement(main + "sheetNames", Sheets.Select(s => new XElement(main + "sheetName", new XAttribute("val", XString.Encode(s))))));
        var names = Names.OrderBy(n => n.Name, StringComparer.OrdinalIgnoreCase).ToList();
        if (names.Count > 0)
        {
            book.Add(new XElement(main + "definedNames", names.Select(n => new XElement(main + "definedName", new XAttribute("name", n.Name),
                n.Formula == null ? null : new XAttribute("refersTo", n.Formula), n.Sheet < 0 ? null : new XAttribute("sheetId", n.Sheet)))));
        }
        if (values)
        {
            var set = new XElement(main + "sheetDataSet");
            for (var i = 0; i < Sheets.Count; i++)
            {
                var data = new XElement(main + "sheetData", new XAttribute("sheetId", i));
                if (Held(i) is { } sheet)
                    Rows(data, main, sheet);
                else if (use != null && use.Sheets.Contains(i))
                    data.SetAttributeValue("refreshError", "1");
                else
                    continue;
                set.Add(data);
            }
            if (set.HasElements)
                book.Add(set);
        }
        return new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), new XElement(main + "externalLink",
            new XAttribute(XNamespace.Xmlns + "mc", Compatibility), new XAttribute(Compatibility + "Ignorable", "x14 xxl21"),
            new XAttribute(XNamespace.Xmlns + "x14", Extended), new XAttribute(XNamespace.Xmlns + "xxl21", Alternate), book));
    }

    /// <summary>The relationships beside the part: to the workbook, and to it by the other ways.</summary>
    public XDocument Relationships(string types) => Relationships(types, PathType, Ways);

    public static XDocument Relationships(string types, string? pathType, LinkWays ways)
    {
        XNamespace package = "http://schemas.openxmlformats.org/package/2006/relationships";
        XElement To(string id, string type, string target) => new(package + "Relationship", new XAttribute("Id", id), new XAttribute("Type", type), new XAttribute("Target", target), new XAttribute("TargetMode", "External"));
        return new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), new XElement(package + "Relationships", To("rId1", pathType ?? types + "externalLinkPath", ways.Target),
            ways.Whole == null ? null : To("rId2", types + "externalLinkPath", ways.Whole),
            ways.Near == null ? null : To(ways.Whole == null ? "rId2" : "rId3", types + "externalLinkPath", ways.Near)));
    }

    /// <summary>Has a part written before name its workbook by other ways.</summary>
    public static void Lead(XDocument part, XNamespace relationships, LinkWays ways)
    {
        var root = part.Root!;
        if (root.Element(root.Name.Namespace + "externalBook") is not { } book)
            return;
        book.SetAttributeValue(relationships + "id", "rId1");
        book.Elements().Where(e => e.Name.LocalName is "alternateUrls" or "AlternateContent").Remove();
        if (Alternates(relationships, ways) is not { } others)
            return;
        // Newer than the format: a reader that does not know it is told to pass over it.
        if (root.Attribute(Compatibility + "Ignorable")?.Value.Split(' ').Any(p => root.GetNamespaceOfPrefix(p) == Alternate) != true)
        {
            root.SetAttributeValue(XNamespace.Xmlns + "xxl21", Alternate);
            root.SetAttributeValue(Compatibility + "Ignorable", ((string?)root.Attribute(Compatibility + "Ignorable") + " xxl21").Trim());
        }
        book.AddFirst(others);
    }

    static XElement? Alternates(XNamespace relationships, LinkWays ways)
    {
        XElement Way(string kind, string id) => new(Alternate + kind, new XAttribute(relationships + "id", id));
        return ways.Whole == null && ways.Near == null ? null : new(Alternate + "alternateUrls",
            ways.Whole == null ? null : Way("absoluteUrl", "rId2"), ways.Near == null ? null : Way("relativeUrl", ways.Whole == null ? "rId2" : "rId3"));
    }

    static void Rows(XElement data, XNamespace main, Worksheet sheet)
    {
        for (var r = 0; r < sheet.Cells.RowCount; r++)
        {
            if (sheet.Cells.Row(r) is not { Count: > 0 } row)
                continue;
            XElement? written = null;
            for (var i = 0; i < row.Count; i++)
            {
                ref readonly var cell = ref row.Cells[i];
                if (cell.Kind == ValueKind.Empty)
                    continue;
                var (kind, text) = cell.Kind switch
                {
                    ValueKind.Number => (null, cell.Number.ToString("R", CultureInfo.InvariantCulture)),
                    ValueKind.Logical => ("b", cell.Number != 0 ? "1" : "0"),
                    ValueKind.Error => ("e", ((CellError)(byte)cell.Number).Stored()),
                    _ => ("str", XString.Encode(cell.TextItem?.ToString() ?? "")),
                };
                written ??= new XElement(main + "row", new XAttribute("r", r + 1));
                written.Add(new XElement(main + "cell", new XAttribute("r", new CellRef(r, cell.Column).ToString()), kind == null ? null : new XAttribute("t", kind), new XElement(main + "v", text)));
            }
            if (written != null)
                data.Add(written);
        }
    }
}
