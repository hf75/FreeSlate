using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.XmlData;

/// <summary>A cell or a column of a table bound to an XML map, as the parts of the sheet say it.</summary>
/// <param name="Column">The place of the column in its table; 0 for a cell by itself.</param>
sealed record Bound(Worksheet Sheet, int Map, string Path, string Type, CellRef Cell, Table? Table, int Column)
{
    public RangeRef Range => Table == null ? new RangeRef(Cell.Row, Cell.Column, Cell.Row, Cell.Column)
        : new RangeRef(Table.DataRows.First, Table.Range.Column + Column, Table.DataRows.Last, Table.Range.Column + Column);

    public XmlBinding Told(Workbook book) => new(new XmlMap(book, book.XmlMaps.Part, Map), Path, Type, Sheet, Range, Table);
}

/// <summary>
/// Which cells of a sheet are bound to XML maps: single ones in a part of their own (tableSingleCells, ECMA-376 Part 1, 18.5.2),
/// columns of tables in the table's part (xmlColumnPr).
/// </summary>
static class XmlBindings
{
    const string RelationshipType = RangeEditor.RelationshipsNamespace + "/tableSingleCells";
    const string ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.tableSingleCells+xml";
    const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    internal const string NoPath = "The XPath is not one of the map's schema.";
    internal const string PathTaken = "The XPath is bound already. An XPath cannot be bound twice in the same XML map.";

    static int Number(XElement? element, string name) => int.TryParse((string?)element?.Attribute(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out var number) ? number : 0;

    static XElement? Child(XElement? element, string name) => element?.Elements().FirstOrDefault(e => e.Name.LocalName == name);

    /// <summary>The part of the sheet's single cells; null where it has none.</summary>
    static string? CellPart(Worksheet sheet) => sheet.Part == null ? null
        : sheet.Workbook.Package.Relationships(sheet.Part).FirstOrDefault(r => r.Is("tableSingleCells") && !r.External && sheet.Workbook.Package.Exists(r.Target))?.Target;

    /// <summary>The cells of a sheet that are bound by themselves.</summary>
    public static IEnumerable<RangeRef> Cells(Worksheet sheet) => CellPart(sheet) == null ? [] : Of(sheet).Where(b => b.Table == null).Select(b => b.Range);

    public static List<Bound> Of(Worksheet sheet)
    {
        var found = new List<Bound>();
        if (CellPart(sheet) is { } part)
        {
            foreach (var cell in sheet.Workbook.Package.ReadXml(part).Root!.Elements().Where(e => e.Name.LocalName == "singleXmlCell"))
            {
                if (Child(Child(cell, "xmlCellPr"), "xmlPr") is { } said && RangeRef.TryParse((string?)cell.Attribute("r") ?? "", out var at))
                    found.Add(new Bound(sheet, Number(said, "mapId"), (string?)said.Attribute("xpath") ?? "", (string?)said.Attribute("xmlDataType") ?? "string", at.First, null, 0));
            }
        }
        foreach (var table in sheet.Workbook.Tables.Where(t => ReferenceEquals(t.Sheet, sheet)))
            found.AddRange(Of(table));
        return found;
    }

    /// <summary>The bound columns of a table.</summary>
    public static List<Bound> Of(Table table)
    {
        var found = new List<Bound>();
        if (!table.Sheet.Workbook.Package.Exists(table.Part))
            return found;
        var root = table.Sheet.Workbook.Package.ReadXml(table.Part).Root!;
        var index = 0;
        foreach (var column in Child(root, "tableColumns")?.Elements().Where(e => e.Name.LocalName == "tableColumn") ?? [])
        {
            if (Child(column, "xmlColumnPr") is { } said)
                found.Add(new Bound(table.Sheet, Number(said, "mapId"), (string?)said.Attribute("xpath") ?? "", (string?)said.Attribute("xmlDataType") ?? "string", table.Range.First, table, index));
            index++;
        }
        return found;
    }

    public static Bound? At(Worksheet sheet, CellRef cell)
    {
        var table = sheet.Workbook.Tables.At(sheet, cell.Row, cell.Column);
        return Of(sheet).Find(b => b.Table == null ? b.Cell == cell : ReferenceEquals(b.Table, table) && b.Table.Range.Column + b.Column == cell.Column);
    }

    // ---------------------------------------------------------------- binding

    /// <summary>What a path leads to in the map's schemas; null where they have no such element or attribute.</summary>
    /// <param name="repeated">The last step of the path whose element may come more than once, -1 for none.</param>
    public static SchemaNode? Find(SchemaSet schemas, XmlMap map, IReadOnlyList<Step> steps, out int repeated)
    {
        repeated = -1;
        SchemaNode? node = null;
        for (var i = 0; i < steps.Count; i++)
        {
            var among = i == 0 ? schemas.Roots.Where(r => r.Name.LocalName == map.RootElement) : schemas.Content(node!);
            node = among.FirstOrDefault(n => n.Name == steps[i].Name && n.IsAttribute == steps[i].IsAttribute);
            if (node == null)
                return null;
            if (node.Repeats)
                repeated = i;
        }
        return node;
    }

    public static void Bind(Worksheet sheet, CellRef cell, XmlMap map, string path, bool repeating, string? namespaces)
    {
        var (book, part) = (sheet.Workbook, sheet.Workbook.XmlMaps.Part);
        RangeEditor.Ready(sheet);
        if (Refusals.Protection(sheet) != null)
            throw new InvalidOperationException(Refusals.Protected);
        var element = map.Element;
        var schemas = part.SetOf(element);
        if (part.Steps(path, namespaces) is not { } steps || Find(schemas, map, steps, out var repeated) is not { } node || schemas.TypeOf(node) is not { } type)
            throw new InvalidOperationException(NoPath);
        var here = At(sheet, cell);
        path = part.Path(steps);
        if (book.Sheets.SelectMany(Of).Any(b => b.Map == map.Id && b.Path == path && (here == null || b != here)))
            throw new InvalidOperationException(PathTaken);
        if (book.Tables.At(sheet, cell.Row, cell.Column) is { } table)
        {
            Column(table, cell.Column - table.Range.Column, map.Id, path, type);
            // The header takes the format too (measured).
            Format(sheet, new RangeRef(table.Range.Row, cell.Column, table.DataRows.Last, cell.Column), type);
        }
        else if (repeating && repeated >= 0)
        {
            Release(sheet, b => b.Cell == cell && b.Table == null);
            sheet.PutValue(cell.Row, cell.Column, CellValue.From(Named(path)));
            var made = TableMaker.Make(sheet, new RangeRef(cell.Row, cell.Column, cell.Row, cell.Column), null, true);
            Column(made, 0, map.Id, path, type);
            Format(sheet, made.Range, type);
        }
        else
        {
            Release(sheet, b => b.Cell == cell && b.Table == null);
            Cell(sheet, cell, map.Id, path, type, null);
            Format(sheet, new RangeRef(cell.Row, cell.Column, cell.Row, cell.Column), type);
        }
        Done(sheet);
    }

    /// <summary>The number format of the type, where the cells have none of their own yet.</summary>
    static void Format(Worksheet sheet, RangeRef range, string type)
    {
        if (XmlValue.Format(type) is not { } format)
            return;
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
            {
                if (sheet.Style(r, c).NumberFormatId == 0)
                    sheet.PutNumberFormat(r, c, format);
            }
        }
    }

    /// <summary>What Excel calls a bound column or cell: the last step of its path.</summary>
    public static string Named(string path) => path[(path.LastIndexOf('/') + 1)..].TrimStart('@');

    /// <summary>The name a new column gets in a table bound to XML: its number (measured). Null in other tables, whose columns have none.</summary>
    public static XAttribute? UniqueName(XElement table, int id) => (string?)table.Attribute("tableType") == "xml" ? new XAttribute("uniqueName", id) : null;

    /// <summary>Says of a table's column what it is bound to; the table is one of XML from then on.</summary>
    public static void Column(Table table, int column, int map, string path, string type) => Change(table, root =>
    {
        var main = root.Name.Namespace;
        root.SetAttributeValue("tableType", "xml");
        var columns = Child(root, "tableColumns")!.Elements().Where(e => e.Name.LocalName == "tableColumn").ToList();
        for (var i = 0; i < columns.Count; i++)
        {
            if (i == column)
                columns[i].SetAttributeValue("uniqueName", Named(path));
            else if (columns[i].Attribute("uniqueName") == null)
                columns[i].SetAttributeValue("uniqueName", (string?)columns[i].Attribute("id"));
        }
        Child(columns[column], "xmlColumnPr")?.Remove();
        var said = new XElement(main + "xmlColumnPr", new XAttribute("mapId", map), new XAttribute("xpath", path), new XAttribute("xmlDataType", type));
        if (Child(columns[column], "extLst") is { } last)
            last.AddBeforeSelf(said);
        else
            columns[column].Add(said);
    });

    static void Change(Table table, Action<XElement> change)
    {
        var book = table.Sheet.Workbook;
        var document = book.Package.ReadXml(table.Part);
        change(document.Root!);
        book.Package.Replace(table.Part, PackageParts.Bytes(document));
        book.TablesChanged();
    }

    /// <summary>Binds a cell by itself: its entry in the sheet's part of single cells.</summary>
    public static void Cell(Worksheet sheet, CellRef cell, int map, string path, string type, string? name) => ChangeCells(sheet, root =>
    {
        var main = root.Name.Namespace;
        // Their numbers are counted together with those of the tables (measured).
        var id = Math.Max(TableMaker.NextId(sheet.Workbook), HighestCell(sheet.Workbook) + 1);
        root.Add(new XElement(main + "singleXmlCell", new XAttribute("id", id), new XAttribute("r", cell.ToString()), new XAttribute("connectionId", "0"),
            new XElement(main + "xmlCellPr", new XAttribute("id", "1"), new XAttribute("uniqueName", name ?? "1"),
                new XElement(main + "xmlPr", new XAttribute("mapId", map), new XAttribute("xpath", path), new XAttribute("xmlDataType", type)))));
    });

    /// <summary>The highest number a cell bound by itself has in the workbook.</summary>
    public static int HighestCell(Workbook book) => book.Sheets.Where(s => s.Part != null).Select(s => HighestCell(book.Package, s.Part!)).DefaultIfEmpty(0).Max();

    /// <summary>The highest number a cell bound by itself has on the sheet of a part.</summary>
    public static int HighestCell(OpcPackage package, string sheet) => package.Relationships(sheet).Where(r => r.Is("tableSingleCells") && !r.External && package.Exists(r.Target))
        .SelectMany(r => package.ReadXml(r.Target).Root!.Elements().Select(e => Number(e, "id"))).DefaultIfEmpty(0).Max();

    static void ChangeCells(Worksheet sheet, Action<XElement> change)
    {
        var package = sheet.Workbook.Package;
        var part = CellPart(sheet);
        var document = part == null ? new XDocument(new XElement(XName.Get("singleXmlCells", Main))) : package.ReadXml(part);
        change(document.Root!);
        if (part == null)
        {
            if (document.Root!.HasElements && sheet.Part != null)
                SheetParts.Add(package, sheet.Part, SheetParts.Free(package, "/xl/tables/tableSingleCells", ".xml"), PackageParts.Bytes(document), RelationshipType, ContentType);
        }
        else if (document.Root!.HasElements)
            package.Replace(part, PackageParts.Bytes(document));
        else
            SheetParts.Remove(package, sheet.Part!, package.Relationships(sheet.Part!).First(r => r.Target == part));
    }

    // ---------------------------------------------------------------- letting go

    public static void Release(Worksheet sheet, Predicate<Bound> which)
    {
        var gone = Of(sheet).FindAll(which);
        if (gone.Count == 0)
            return;
        if (gone.Any(b => b.Table == null))
        {
            ChangeCells(sheet, root => root.Elements().Where(e => RangeRef.TryParse((string?)e.Attribute("r") ?? "", out var at) && gone.Exists(b => b.Table == null && b.Cell == at.First)).ToList().ForEach(e => e.Remove()));
        }
        foreach (var group in gone.Where(b => b.Table != null).GroupBy(b => b.Table!))
        {
            Change(group.Key, root =>
            {
                var columns = Child(root, "tableColumns")!.Elements().Where(e => e.Name.LocalName == "tableColumn").ToList();
                foreach (var bound in group)
                    Child(columns[bound.Column], "xmlColumnPr")?.Remove();
            });
        }
        Done(sheet);
    }

    /// <summary>Lets go of all that is bound to a map; its tables are tables like any others then (measured).</summary>
    public static void Release(Workbook book, int map)
    {
        foreach (var sheet in book.Sheets)
        {
            var tables = Of(sheet).Where(b => b.Map == map && b.Table != null).Select(b => b.Table!).Distinct().ToList();
            Release(sheet, b => b.Map == map);
            foreach (var table in tables.Where(t => Of(t).Count == 0))
                Change(table, Unbind);
        }
    }

    /// <summary>Makes a table's part that of one that has nothing to do with XML.</summary>
    public static void Unbind(XElement table)
    {
        if ((string?)table.Attribute("tableType") != "xml")
            return;
        table.SetAttributeValue("tableType", null);
        table.SetAttributeValue("connectionId", null);
        foreach (var column in table.Descendants().Where(e => e.Name.LocalName == "tableColumn"))
        {
            column.SetAttributeValue("uniqueName", null);
            Child(column, "xmlColumnPr")?.Remove();
        }
    }

    /// <summary>
    /// Numbers the cells bound by themselves on a copy of a sheet anew. The copy stays bound as the sheet is, and an import fills
    /// both (measured, though Excel binds nothing twice where it is asked to).
    /// </summary>
    public static void Renumber(Workbook book, string sheet, Dictionary<string, string> copies)
    {
        var package = book.Package;
        foreach (var relationship in package.Relationships(sheet).Where(r => r.Is("tableSingleCells") && !r.External && package.Exists(r.Target)).ToList())
        {
            var document = package.ReadXml(relationship.Target);
            var id = TableMaker.NextId(book);
            foreach (var cell in document.Root!.Elements().Where(e => e.Name.LocalName == "singleXmlCell"))
                cell.SetAttributeValue("id", id++);
            package.Replace(relationship.Target, PackageParts.Bytes(document));
            // It is no table: what gives the copies of tables their names is not to touch it.
            copies.Where(c => string.Equals(c.Value, relationship.Target, StringComparison.OrdinalIgnoreCase)).ToList().ForEach(c => copies.Remove(c.Key));
        }
    }

    /// <summary>The cells bound by themselves follow an edit of the sheet; one that is deleted is not bound any more.</summary>
    public static void Rewrite(CellEdit edit)
    {
        var sheet = edit.Sheet;
        if (sheet.Part == null || CellPart(sheet) is not { } part)
            return;
        var package = sheet.Workbook.Package;
        var changed = false;
        var root = package.ReadXml(part).Root!;
        var moved = new List<(XElement Cell, Worksheet Sheet)>();
        foreach (var cell in root.Elements().Where(e => e.Name.LocalName == "singleXmlCell").ToList())
        {
            if (!RangeRef.TryParse((string?)cell.Attribute("r") ?? "", out var range))
                continue;
            var (named, area) = (sheet, range);
            switch (edit.Map(ref named, ref area, false))
            {
                case Fate.Moved when ReferenceEquals(named, sheet):
                    cell.SetAttributeValue("r", area.First.ToString());
                    changed = true;
                    break;
                case Fate.Moved:
                    cell.SetAttributeValue("r", area.First.ToString());
                    moved.Add((cell, named));
                    changed = true;
                    break;
                case Fate.Lost:
                    cell.Remove();
                    changed = true;
                    break;
            }
        }
        if (!changed)
            return;
        moved.ForEach(m => m.Cell.Remove());
        ChangeCells(sheet, now => now.ReplaceNodes(root.Elements().Select(e => new XElement(e))));
        foreach (var (cell, target) in moved)
            ChangeCells(target, now => now.Add(new XElement(cell)));
    }

    static void Done(Worksheet sheet)
    {
        sheet.MarkupChanged();
        sheet.Touch();
        sheet.Workbook.Edited();
        sheet.Workbook.Revision++;
    }
}
