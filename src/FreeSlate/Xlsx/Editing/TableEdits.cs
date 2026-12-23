using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// Tables after an edit that moves cells (measured against Excel 16): a table moves, grows and shrinks with its range;
/// rows put in among its rows of data take the formulas of its calculated columns; columns put in among its columns
/// are new columns of it, named as Excel names them; columns taken out take their columns with them, and a reference
/// to one of those (Sales[Qty], [@Qty]) becomes #REF!, as does every reference to a table that is gone with all its
/// rows or all its columns.
/// </summary>
static class TableEdits
{
    /// <summary>What becomes of references into tables: #REF! for tables and columns the edit takes away.</summary>
    public static Func<TableRefNode, Worksheet?, int, int, Node?>? Lost(LineEdit edit)
    {
        var gone = new HashSet<Table>();
        var columns = new Dictionary<Table, HashSet<string>>();
        foreach (var table in edit.Sheet.Workbook.Tables)
        {
            if (!ReferenceEquals(table.Sheet, edit.Sheet))
                continue;
            var (named, range) = (edit.Sheet, table.Range);
            if (edit.Map(ref named, ref range, false) == Fate.Lost)
            {
                gone.Add(table);
                continue;
            }
            if (edit is { Rows: false, Insert: false } && edit.BandFirst <= table.Range.Row && edit.BandLast >= table.Range.LastRow)
            {
                for (var c = Math.Max(edit.At, table.Range.Column); c <= Math.Min(edit.Last, table.Range.LastColumn); c++)
                {
                    if (c - table.Range.Column < table.Columns.Count)
                        (columns.TryGetValue(table, out var set) ? set : columns[table] = new HashSet<string>(StringComparer.OrdinalIgnoreCase)).Add(table.Columns[c - table.Range.Column].Name);
                }
            }
        }
        return gone.Count == 0 && columns.Count == 0 ? null : Lost(edit.Sheet.Workbook, gone, columns);
    }

    /// <summary>#REF! for references to tables that go and to columns that go, by their names.</summary>
    public static Func<TableRefNode, Worksheet?, int, int, Node?> Lost(Workbook book, HashSet<Table> gone, Dictionary<Table, HashSet<string>> columns)
    {
        return (node, sheet, row, column) =>
        {
            var table = node.Table != null ? book.Tables[node.Table] : sheet != null ? book.Tables.At(sheet, row, column) : null;
            if (table == null)
                return null;
            if (gone.Contains(table))
                return new ErrorNode(CellError.Reference, "#REF!") { Space = node.Space };
            if (!columns.TryGetValue(table, out var deleted) || StructuredReference.Parse(node.Table, node.Specifier) is not { } reference)
                return null;
            if (reference.FirstColumn != null && deleted.Contains(reference.FirstColumn) || reference.LastColumn != null && deleted.Contains(reference.LastColumn))
                return new ErrorNode(CellError.Reference, "#REF!") { Space = node.Space };
            return null;
        };
    }

    /// <summary>Rewrites the parts of the tables of the edited sheet; tables that are gone leave the sheet.</summary>
    public static void Rewrite(LineEdit edit, ReferenceRewriter rewriter)
    {
        var sheet = edit.Sheet;
        var book = sheet.Workbook;
        var package = book.Package;
        if (sheet.Part == null)
            return;
        var changed = false;
        var unfiltered = new List<string>();
        foreach (var table in book.Tables.Where(t => ReferenceEquals(t.Sheet, sheet) && t.Part != null).ToList())
        {
            var (named, range) = (sheet, table.Range);
            var fate = edit.Map(ref named, ref range, false);
            if (fate == Fate.Lost)
            {
                if (package.Relationships(sheet.Part).FirstOrDefault(r => r.Is("table") && string.Equals(r.Target, table.Part, StringComparison.OrdinalIgnoreCase)) is { } relationship)
                {
                    PackageEdits.Remove(package, sheet.Part, relationship);
                    TableParts(sheet, relationship.Id);
                }
                changed = true;
                continue;
            }
            var document = package.ReadXml(table.Part!);
            var root = document.Root!;
            var main = root.Name.Namespace;
            var touched = false;
            if (fate == Fate.Moved)
            {
                root.SetAttributeValue("ref", range.ToMarkup());
                touched = true;
                if (!edit.Rows)
                {
                    var filters = root.Descendants(main + "filterColumn").Count();
                    touched |= Columns(root, main, table, range, edit);
                    if (root.Descendants(main + "filterColumn").Count() < filters)
                        unfiltered.Add(table.Part!);
                }
            }
            foreach (var filter in root.Elements(main + "autoFilter"))
            {
                if (fate == Fate.Moved)
                    filter.SetAttributeValue("ref", (table.TotalsRows > 0 ? range with { LastRow = range.LastRow - 1 } : range).ToMarkup());
                foreach (var sort in filter.Elements(main + "sortState"))
                    touched |= Sort(sort, sheet, edit);
            }
            foreach (var sort in root.Elements(main + "sortState"))
                touched |= Sort(sort, sheet, edit);
            // The totals' formulas name the cells they named, wherever the row is; a calculated column's is written for
            // the first row of data, and read by a row that stays: the first may have gone, or have come only now.
            var (first, stays) = (range.Row + table.HeaderRows, Stays(table, edit));
            foreach (var formula in root.Descendants().Where(e => e.Name.LocalName is "calculatedColumnFormula" or "totalsRowFormula").ToList())
            {
                var at = table.Range.Column;
                var (from, to) = formula.Name.LocalName == "calculatedColumnFormula" && stays is { } row ? (row, fate == Fate.Moved && edit.Rows ? edit.Line(row) : row) : (first, first);
                if (FormulaParser.TryParse(from == first ? formula.Value : FormulaText.At(new Formula(formula.Value, table.DataRows.First, at), from, at), from, at) is not { } parsed)
                    continue;
                var written = FormulaWriter.Write(rewriter.Cell(parsed, sheet, from, at, sheet, to, at) ?? parsed, to, at);
                if (to != first && formula.Name.LocalName == "calculatedColumnFormula")
                    written = FormulaText.At(new Formula(written, to, at), first, at);
                if (written == formula.Value)
                    continue;
                formula.Value = written;
                touched = true;
            }
            if (fate == Fate.Moved && edit is { Rows: true, Insert: true } && table.Range.Row < edit.At && edit.At <= table.Range.LastRow)
                Calculated(sheet, root, main, range, table.HeaderRows, edit);
            if (touched)
            {
                package.Replace(table.Part!, PackageParts.Bytes(document));
                changed = true;
            }
        }
        if (changed)
            book.TablesChanged();
        // The rows the filter of a column hid that was taken out are shown again, but for those the other filters hide (measured).
        foreach (var table in book.Tables.Where(t => unfiltered.Contains(t.Part)).ToList())
            Sorting.Filtering.Reapply(table);
    }

    /// <summary>The first row of a table's data an edit of rows leaves in place or moves; null where it leaves none.</summary>
    static int? Stays(Table table, LineEdit edit)
    {
        var (first, last) = table.DataRows;
        if (!edit.Rows || edit.BandFirst > table.Range.Column || edit.BandLast < table.Range.LastColumn)
            return first;
        for (var r = first; r <= last; r++)
        {
            if (edit.Line(r) >= 0)
                return r;
        }
        return null;
    }

    /// <summary>
    /// Carries an edit that moves no cell of a table through the formulas of all tables: those of their calculated
    /// columns, written for the first row of data, and those of their totals.
    /// </summary>
    public static void Formulas(Workbook book, ReferenceRewriter rewriter)
    {
        var changed = false;
        foreach (var table in book.Tables.ToList())
        {
            var document = book.Package.ReadXml(table.Part);
            var touched = false;
            foreach (var formula in document.Root!.Descendants().Where(e => e.Name.LocalName is "calculatedColumnFormula" or "totalsRowFormula").ToList())
            {
                var (row, column) = (formula.Name.LocalName == "totalsRowFormula" ? table.Range.LastRow : table.DataRows.First, table.Range.Column);
                if (FormulaParser.TryParse(formula.Value, row, column) is not { } parsed || rewriter.Cell(parsed, table.Sheet, row, column, table.Sheet, row, column) is not { } rewritten)
                    continue;
                formula.Value = FormulaWriter.Write(rewritten, row, column);
                touched = true;
            }
            if (!touched)
                continue;
            book.Package.Replace(table.Part, PackageParts.Bytes(document));
            changed = true;
        }
        if (changed)
            book.TablesChanged();
    }

    /// <summary>
    /// Columns put in among a table's columns are columns of it with names of their own (Column1, as Excel names them
    /// in English), written into their header cells; columns taken out leave it. False where its columns stay.
    /// </summary>
    static bool Columns(XElement root, XNamespace main, Table table, RangeRef range, LineEdit edit)
    {
        var list = root.Element(main + "tableColumns");
        if (list == null)
            return false;
        var columns = list.Elements(main + "tableColumn").ToList();
        var changed = false;
        if (edit.Insert)
        {
            var at = edit.At - table.Range.Column;
            if (at <= 0 || at > columns.Count - 1 + 1 || edit.At > table.Range.LastColumn)
                return false;
            var names = table.Columns.Select(c => c.Known).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var id = columns.Select(c => int.TryParse((string?)c.Attribute("id"), out var n) ? n : 0).DefaultIfEmpty(0).Max();
            var anchor = columns[at - 1];
            var name = table.Columns[at - 1].Known;
            for (var i = 0; i < edit.Count; i++)
            {
                name = TableEditor.NewName(table.Sheet.Workbook, name, names);
                names.Add(name);
                var made = new XElement(main + "tableColumn", new XAttribute("id", ++id), XmlData.XmlBindings.UniqueName(root, id), new XAttribute("name", RangeTables.Markup(name)));
                anchor.AddAfterSelf(made);
                anchor = made;
                if (table.HeaderRows > 0)
                    table.Sheet.PutValue(range.Row, edit.At + i, CellValue.From(name));
            }
            changed = true;
        }
        else
        {
            for (var c = Math.Max(edit.At, table.Range.Column); c <= Math.Min(edit.Last, table.Range.LastColumn); c++)
            {
                var index = c - table.Range.Column;
                if (index < columns.Count)
                {
                    columns[index].Remove();
                    changed = true;
                }
            }
        }
        if (changed)
            list.SetAttributeValue("count", list.Elements(main + "tableColumn").Count());
        // The filter's columns by their place in the table.
        foreach (var filter in root.Elements(main + "autoFilter").SelectMany(f => f.Elements(main + "filterColumn")).ToList())
        {
            if (!int.TryParse((string?)filter.Attribute("colId"), out var colId))
                continue;
            var at = edit.Line(table.Range.Column + colId);
            if (at < 0)
                filter.Remove();
            else if (at - range.Column != colId)
                filter.SetAttributeValue("colId", at - range.Column);
        }
        return changed;
    }

    /// <summary>Rows put in among a table's rows of data take the formulas of its calculated columns (measured: =[@Qty]*2 in each new row).</summary>
    static void Calculated(Worksheet sheet, XElement root, XNamespace main, RangeRef range, int headers, LineEdit edit)
    {
        var columns = root.Element(main + "tableColumns")?.Elements(main + "tableColumn").ToList();
        if (columns == null)
            return;
        for (var i = 0; i < columns.Count && range.Column + i <= range.LastColumn; i++)
        {
            if (columns[i].Element(main + "calculatedColumnFormula") is not { } calculated || calculated.Value.Length == 0)
                continue;
            var column = range.Column + i;
            if (column < edit.BandFirst || column > edit.BandLast)
                continue;
            TableEditor.Fill(sheet, new Formula(calculated.Value, range.Row + headers, column), (string?)calculated.Attribute("array") is "1" or "true",
                edit.At, Math.Min(edit.At + edit.Count, Grid.Rows) - 1, empty: false);
        }
    }

    static bool Sort(XElement sort, Worksheet sheet, CellEdit edit)
    {
        var changed = false;
        foreach (var target in new[] { sort }.Concat(SortMarkup.Conditions(sort)).ToList())
        {
            if ((string?)target.Attribute("ref") is not { } text || !RangeRef.TryParse(text, out var range))
                continue;
            var (named, area) = (sheet, range);
            switch (edit.Map(ref named, ref area, range.IsSingleCell))
            {
                case Fate.Moved:
                    target.SetAttributeValue("ref", area.ToMarkup());
                    changed = true;
                    break;
                case Fate.Lost when target != sort:
                    SortMarkup.Remove(target);
                    changed = true;
                    break;
            }
        }
        return changed;
    }

    /// <summary>Takes a table's entry out of the sheet's list of table parts.</summary>
    internal static void TableParts(Worksheet sheet, string id)
    {
        for (var i = 0; i < sheet.Sections.Count; i++)
        {
            var section = sheet.Sections[i];
            if (section.Name != "tableParts" || section.Markup == null || SheetMarkup.Parse(section.Markup) is not { } element)
                continue;
            var parts = element.Elements().Where(e => e.Name.LocalName == "tablePart").ToList();
            var match = parts.FirstOrDefault(p => p.Attributes().Any(a => a.Name.LocalName == "id" && a.Value == id));
            if (match == null)
                continue;
            match.Remove();
            if (parts.Count == 1)
                sheet.Sections.RemoveAt(i);
            else
            {
                element.SetAttributeValue("count", parts.Count - 1);
                section.Markup = element.ToString(SaveOptions.DisableFormatting);
            }
            return;
        }
    }
}

/// <summary>Parts of the package changed in place: the package reads and saves them as they are now.</summary>
static class PackageEdits
{
    static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    static readonly XNamespace ContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";

    /// <summary>Takes a part away with the relationship that names it and its content type.</summary>
    public static void Remove(OpcPackage package, string source, Relationship relationship)
    {
        var relationshipsPart = OpcPackage.RelationshipsPart(source);
        if (package.Exists(relationshipsPart))
        {
            var relationships = package.ReadXml(relationshipsPart);
            relationships.Root!.Elements(Relationships + "Relationship").Where(r => (string?)r.Attribute("Id") == relationship.Id).Remove();
            package.Replace(relationshipsPart, PackageParts.Bytes(relationships));
        }
        if (relationship.External || !package.Exists(relationship.Target))
            return;
        package.Remove(relationship.Target);
        if (package.Exists(OpcPackage.RelationshipsPart(relationship.Target)))
            package.Remove(OpcPackage.RelationshipsPart(relationship.Target));
        var types = package.ReadXml(OpcPackage.ContentTypesPart);
        types.Root!.Elements(ContentTypes + "Override").Where(o => string.Equals((string?)o.Attribute("PartName"), relationship.Target, StringComparison.OrdinalIgnoreCase)).Remove();
        package.Replace(OpcPackage.ContentTypesPart, PackageParts.Bytes(types));
    }
}
