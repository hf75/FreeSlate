using System.Globalization;
using System.Xml.Linq;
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

    /// <summary>The program an object of another file belongs to: Word.Document.12; empty for a workbook.</summary>
    public string Program = "";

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
    // those of the sheets the file keeps nothing of are null: a reference to one is #REF!.
    readonly List<Worksheet?> held = [];
    Workbook? holder;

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

    /// <summary>The kept cells of a sheet by its number; null where a reference to it is #REF!.</summary>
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
                (result.Kind, result.Ways) = (LinkSourceKind.Dde, new((string?)dde.Attribute("ddeService") + "|" + (string?)dde.Attribute("ddeTopic")));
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
            // One that could not be read when the values were last brought over is #REF!, unless values of it were kept
            // before (measured: 7 of a sheet marked so is 7).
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

    /// <summary>The relationship an element names, else the only one the part has to something outside.</summary>
    static Opc.Relationship? Path(Workbook book, string part, XElement element)
    {
        var id = element.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Value;
        return id == null ? book.Package.Relationships(part).FirstOrDefault(r => r.External) : book.Package.Relationship(part, id);
    }

    // ----------------------------------------------------------------------------------------------------------
    // Writing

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
