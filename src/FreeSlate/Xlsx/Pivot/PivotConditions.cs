using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// The conditional formats of pivot tables. Their rules stand on the sheet as all rules do, marked as a pivot table's; the
/// table lists which of its parts each of them is for (conditionalFormats, tied to the rule by its priority; rules Excel
/// 2010 brought in the table's extension, tied by an id). Whenever the table is laid out, the rules get the cells the parts
/// take then. Measured with tests/corpus/xlsx/questions/make, p4; the comments name the blocks.
/// </summary>
static class PivotConditions
{
    const string Extension = "{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}";
    static readonly XNamespace X14 = SheetSections.X14;

    // ------------------------------------------------------------------------------------------------------------
    // What a table lists

    /// <summary>The conditional formats a table lists: those of its definition, then those of its extension.</summary>
    public static List<XElement> Listed(PivotTable table)
    {
        var (root, main) = (table.Root, table.Main);
        var list = root.Element(main + "conditionalFormats")?.Elements(main + "conditionalFormat").ToList() ?? [];
        if (root.Element(main + "extLst") is { } extensions)
            list.AddRange(extensions.Descendants(X14 + "conditionalFormat"));
        return list;
    }

    public static List<PivotArea> Areas(XElement listed) => [.. listed.Descendants().Where(e => e.Name.LocalName == "pivotArea").Select(PivotArea.Read)];

    static int Priority(XElement element) => PivotMarkup.Int(element, "priority") ?? 0;

    static string? Id(XElement element) => (string?)element.Attribute("id");

    /// <summary>Whether a rule of the sheet is the one a table lists: by its id where it is one of the extensions', else by its priority.</summary>
    public static bool Is(XElement listed, XElement rule) => listed.Name.Namespace == X14
        ? rule.Name.Namespace == X14 && string.Equals(Id(listed), Id(rule), StringComparison.OrdinalIgnoreCase)
        : rule.Name.Namespace != X14 && Priority(listed) == Priority(rule);

    public static PivotConditionScope Scope(XElement listed) => (string?)listed.Attribute("scope") switch
    {
        "field" => PivotConditionScope.Fields, "data" => PivotConditionScope.Values, _ => PivotConditionScope.Cells,
    };

    public static PivotConditionGroups Groups(XElement listed) => (string?)listed.Attribute("type") switch
    {
        "row" => PivotConditionGroups.Rows, "column" => PivotConditionGroups.Columns, _ => PivotConditionGroups.All,
    };

    /// <summary>Takes a conditional format off a table's list, and the list where nothing is left in it.</summary>
    static void Take(XElement listed)
    {
        var list = listed.Parent!;
        listed.Remove();
        if (list.HasElements)
        {
            list.SetAttributeValue("count", list.Elements().Count());
            return;
        }
        for (var empty = list; empty is { HasElements: false, Parent: { } parent } && empty.Name.LocalName is "conditionalFormats" or "pivotTableDefinition" or "ext" or "extLst"; empty = parent)
        {
            // What the extension says beside its conditional formats stays (altText, hideValuesRow).
            if (empty.Name.LocalName == "pivotTableDefinition" && empty.Attributes().Any(a => !a.IsNamespaceDeclaration))
                break;
            empty.Remove();
        }
    }

    /// <summary>Takes all conditional formats off a table's lists; their rules go when the table is laid out.</summary>
    public static void Forget(PivotTable table)
    {
        foreach (var listed in Listed(table))
            Take(listed);
    }

    /// <summary>Notes a rule of the sheet as one for parts of a table.</summary>
    /// <param name="id">The rule's id where it is one of the sheet's extensions.</param>
    static XElement Add(PivotTable table, int priority, string? id)
    {
        var main = table.Main;
        XElement list, made;
        if (id == null)
        {
            list = PivotMarkup.Child(table.Root, "conditionalFormats", PivotMarkup.TableOrder);
            made = new XElement(main + "conditionalFormat", new XAttribute("priority", priority));
        }
        else
        {
            var extensions = PivotMarkup.Child(table.Root, "extLst", PivotMarkup.TableOrder);
            var extension = extensions.Elements(main + "ext").FirstOrDefault(e => string.Equals((string?)e.Attribute("uri"), Extension, StringComparison.OrdinalIgnoreCase));
            if (extension == null)
                extensions.Add(extension = new XElement(main + "ext", new XAttribute("uri", Extension), new XAttribute(XNamespace.Xmlns + "x14", X14.NamespaceName)));
            if (extension.Element(X14 + "pivotTableDefinition") is not { } definition)
                extension.Add(definition = new XElement(X14 + "pivotTableDefinition"));
            if (definition.Element(X14 + "conditionalFormats") is not { } own)
                definition.Add(own = new XElement(X14 + "conditionalFormats"));
            list = own;
            made = new XElement(X14 + "conditionalFormat", new XAttribute("priority", priority), new XAttribute("id", id));
        }
        list.Add(made);
        list.SetAttributeValue("count", list.Elements().Count());
        return made;
    }

    static void SetAreas(PivotTable table, XElement listed, IReadOnlyList<PivotArea> areas)
    {
        // The attributes stand in the order Excel writes them in.
        var attributes = new[] { "scope", "type", "priority", "id" }.Select(name => listed.Attribute(name)).OfType<XAttribute>().ToList();
        listed.ReplaceAttributes(attributes);
        listed.Elements().Where(e => e.Name.LocalName == "pivotAreas").Remove();
        listed.AddFirst(new XElement(listed.Name.Namespace + "pivotAreas", new XAttribute("count", areas.Count), areas.Select(a => a.Write(table.Main))));
    }

    // ------------------------------------------------------------------------------------------------------------
    // The sheet's rules

    /// <summary>Whether a sheet has a conditional format of a pivot table, told without reading its markup.</summary>
    static bool Any(Worksheet sheet, bool pivot) => sheet.Sections.Exists(s => s.Markup != null && s.Name is "conditionalFormatting" or "extLst"
        && s.Markup!.Contains("conditionalFormatting", StringComparison.Ordinal) && (!pivot || s.Markup.Contains("pivot=", StringComparison.Ordinal)));

    /// <summary>
    /// Gives the rules of pivot tables on a sheet other cells. The older and the newer part of a data bar's rule go
    /// together; rules that stood in one element and get different cells are parted.
    /// </summary>
    /// <param name="cells">For a rule its cells now: null for one that stays as it is, <see cref="Gone"/> for one that goes.</param>
    static void Place(Worksheet sheet, Func<XElement, IReadOnlyList<RangeRef>?> cells)
    {
        if (!Any(sheet, pivot: true))
            return;
        var changed = false;
        // The ranges of the bars whose settings the sheet's extensions carry on, by the ids that tie both.
        var bars = new Dictionary<string, IReadOnlyList<RangeRef>>(StringComparer.OrdinalIgnoreCase);
        foreach (var extended in new[] { false, true })
        {
            for (var i = 0; i < sheet.Sections.Count; i++)
            {
                var section = sheet.Sections[i];
                if (section.Markup == null || section.Name != (extended ? "extLst" : "conditionalFormatting") || !section.Markup.Contains("pivot=", StringComparison.Ordinal)
                    || SheetMarkup.Parse(section.Markup) is not { } root)
                    continue;
                // The element parted has to stand in one that takes its parts.
                var holder = new XElement("holder", root);
                var touched = false;
                foreach (var format in holder.Descendants().Where(e => e.Name.LocalName == "conditionalFormatting" && e.Name.Namespace == X14 == extended && (string?)e.Attribute("pivot") is "1" or "true").ToList())
                {
                    var places = new List<(XElement Rule, IReadOnlyList<RangeRef>? Cells)>();
                    foreach (var rule in format.Elements().Where(e => e.Name.LocalName == "cfRule"))
                    {
                        var place = extended && Id(rule) is { } twin && bars.TryGetValue(twin, out var known) ? known : cells(rule);
                        places.Add((rule, place));
                        if (!extended && place != null && rule.Descendants(X14 + "id").FirstOrDefault()?.Value is { } id)
                            bars[id] = place;
                    }
                    if (places.TrueForAll(p => p.Cells == null))
                        continue;
                    touched = true;
                    var after = format;
                    foreach (var group in places.Where(p => !ReferenceEquals(p.Cells, Gone)).GroupBy(p => p.Cells == null ? null : SheetMarkup.Sqref(p.Cells)))
                    {
                        var made = new XElement(format);
                        made.Elements().Where(e => e.Name.LocalName == "cfRule").Remove();
                        // The rules stand before the cells they are for in the newer part.
                        foreach (var (rule, _) in group.Reverse())
                            made.AddFirst(new XElement(rule));
                        if (group.Key != null)
                        {
                            if (!extended)
                                made.SetAttributeValue("sqref", group.Key);
                            else if (made.Elements().FirstOrDefault(e => e.Name.LocalName == "sqref") is { } sqref)
                                sqref.Value = group.Key;
                            else
                                made.Add(new XElement(XName.Get("sqref", SheetSections.Xm), group.Key));
                        }
                        after.AddAfterSelf(made);
                        after = made;
                    }
                    format.Remove();
                }
                if (!touched)
                    continue;
                changed = true;
                sheet.Sections.RemoveAt(i);
                foreach (var element in holder.Elements())
                {
                    if (extended)
                    {
                        foreach (var empty in element.DescendantsAndSelf().Where(e => e.Name.LocalName is "conditionalFormattings").Where(e => !e.HasElements).ToList())
                        {
                            var ext = empty.Parent;
                            empty.Remove();
                            if (ext is { HasElements: false, Parent: not null })
                                ext.Remove();
                        }
                        if (!element.HasElements)
                            continue;
                    }
                    sheet.Sections.Insert(i++, new SheetSection(section.Name, element.ToString(SaveOptions.DisableFormatting)));
                }
                i--;
            }
        }
        if (!changed)
            return;
        sheet.MarkupChanged();
        sheet.Touch();
    }

    /// <summary>Says of a rule that it goes.</summary>
    static readonly IReadOnlyList<RangeRef> Gone = [];

    // ------------------------------------------------------------------------------------------------------------
    // With the table

    /// <summary>
    /// Gives the conditional formats of a table the cells that show their parts after it was laid out. One that names a
    /// field that is off the table goes with its rule ("a field taken off"); one whose items are not to be seen keeps its
    /// rule, which has no cells until they are ("its item hidden"). From rules given to cells of the sheet the values of the
    /// table are taken out ("a condition on the report").
    /// </summary>
    public static void Lay(PivotTable table)
    {
        var sheet = table.Sheet;
        if (!Any(sheet, pivot: false))
            return;
        var report = new PivotReport(table);
        var written = false;
        var places = new List<(XElement Listed, IReadOnlyList<RangeRef> Cells)>();
        foreach (var listed in Listed(table))
        {
            var areas = Areas(listed);
            if (areas.Count == 0 || !areas.TrueForAll(a => PivotFormats.On(table.Definition, a)))
            {
                Take(listed);
                written = true;
                continue;
            }
            places.Add((listed, [.. areas.SelectMany(report.Cells)]));
        }
        if (written)
            table.Write();
        var others = Others(table);
        Place(sheet, rule => places.Find(p => Is(p.Listed, rule)) is { Listed: not null } place ? place.Cells
            : others == null || others.Exists(o => Is(o, rule)) || IsTwin(rule) ? null : Gone);
        if (report.ValueCells is { } data)
        {
            var edit = new Formulas.Overwrite(sheet, data);
            if (SheetMarkup.Rewrite(sheet, edit, new Formulas.ReferenceRewriter(sheet.Workbook, edit), SheetMarkup.Kinds.OwnConditions))
                sheet.MarkupChanged();
        }
    }

    /// <summary>What a bar's newer part says belongs to the older one, which has the priority.</summary>
    static bool IsTwin(XElement rule) => rule.Name.Namespace == X14 && rule.Attribute("priority") == null;

    /// <summary>What the other tables of the table's sheet list; null where one of them cannot be read.</summary>
    static List<XElement>? Others(PivotTable table)
    {
        var list = new List<XElement>();
        try
        {
            foreach (var other in table.Sheet.PivotTables)
            {
                if (!ReferenceEquals(other, table))
                    list.AddRange(Listed(other));
            }
        }
        catch (InvalidDataException)
        {
            return null;
        }
        return list;
    }

    /// <summary>Takes the rules of a table off its sheet: the table goes.</summary>
    public static void Drop(PivotTable table)
    {
        var listed = Listed(table);
        if (listed.Count > 0)
            Place(table.Sheet, rule => listed.Exists(l => Is(l, rule)) ? Gone : null);
    }

    // ------------------------------------------------------------------------------------------------------------
    // Rules given and taken

    /// <summary>The table whose values some ranges are, all of them; null for cells of the sheet, for labels, and where some of the cells are others.</summary>
    public static PivotTable? Of(Worksheet sheet, IReadOnlyList<RangeRef> ranges)
    {
        foreach (var table in sheet.PivotTables)
        {
            try
            {
                if (table.TableRange.Intersect(ranges[0]) != null && new PivotReport(table).ValueCells is { } data && ranges.All(data.Contains))
                    return table;
            }
            catch (InvalidDataException)
            {
                // A definition nobody can read has no values.
            }
        }
        return null;
    }

    /// <summary>Notes a rule given to values of a table: it is for the parts these cells are, wherever the table shows them next.</summary>
    /// <param name="top">Whether the rule is for the highest or lowest values: the table says of these alone which values they are taken from.</param>
    public static void Given(PivotTable table, IReadOnlyList<RangeRef> ranges, int priority, string? id, bool top = false)
    {
        var report = new PivotReport(table);
        var listed = Add(table, priority, id);
        if (top)
            listed.SetAttributeValue("type", "all");
        SetAreas(table, listed, [.. ranges.SelectMany(report.ConditionAreas)]);
        table.Write();
    }

    /// <summary>Makes room for a rule before all others: the tables name their rules by the priorities.</summary>
    public static void Shift(Worksheet sheet) => Renumber(sheet, p => p + 1);

    /// <summary>Gives the rules the tables of a sheet list other places in the order the sheet's rules are looked at.</summary>
    public static void Renumber(Worksheet sheet, Func<int, int> number)
    {
        foreach (var table in sheet.PivotTables)
        {
            try
            {
                var listed = Listed(table).Where(l => l.Attribute("priority") != null).ToList();
                if (listed.Count == 0)
                    continue;
                foreach (var format in listed)
                    format.SetAttributeValue("priority", number(Priority(format)));
                table.Write();
            }
            catch (InvalidDataException)
            {
            }
        }
    }

    /// <summary>Takes a rule that goes off the list of its table.</summary>
    public static void Remove(Worksheet sheet, XElement rule)
    {
        foreach (var table in sheet.PivotTables)
        {
            try
            {
                var listed = Listed(table).Where(l => Is(l, rule)).ToList();
                listed.ForEach(Take);
                if (listed.Count > 0)
                    table.Write();
            }
            catch (InvalidDataException)
            {
            }
        }
    }

    /// <summary>
    /// The conditional formats of cells are cleared: a rule of a pivot table that has some of them is one for the parts its
    /// other cells are from then on, those above, below, left and right of the ones cleared ("a condition cleared").
    /// </summary>
    public static void Cleared(Worksheet sheet, RangeRef range)
    {
        if (!Any(sheet, pivot: true))
            return;
        foreach (var table in sheet.PivotTables)
        {
            PivotReport report;
            try
            {
                if (table.TableRange.Intersect(range) == null || Listed(table).Count == 0)
                    continue;
                report = new PivotReport(table);
            }
            catch (InvalidDataException)
            {
                continue;
            }
            var places = new List<(XElement Listed, IReadOnlyList<RangeRef> Cells)>();
            var listed = Listed(table);
            foreach (var format in listed.ToList())
            {
                var cells = Areas(format).SelectMany(report.Cells).ToList();
                if (!cells.Exists(c => c.Intersects(range)))
                    continue;
                // The cells left stand in the order of the pieces until the table is laid out next, then in that of the parts.
                var left = cells.SelectMany(c => Without(c, range)).ToList();
                if (left.Count == 0)
                {
                    places.Add((new XElement(format), Gone));
                    Take(format);
                    continue;
                }
                var areas = left.SelectMany(report.ConditionAreas).ToList();
                format.SetAttributeValue("scope", null);
                if ((string?)format.Attribute("type") is "row" or "column")
                    format.SetAttributeValue("type", "all");
                SetAreas(table, format, areas);
                places.Add((format, left));
            }
            if (places.Count == 0)
                continue;
            table.Write();
            Place(sheet, rule => places.Find(p => Is(p.Listed, rule)) is { Listed: not null } place ? place.Cells : null);
        }
    }

    /// <summary>What is left of a range without the cells of another: above them, below, left and right of them.</summary>
    internal static IEnumerable<RangeRef> Without(RangeRef range, RangeRef other)
    {
        if (range.Intersect(other) is not { } cut)
        {
            yield return range;
            yield break;
        }
        if (cut.Row > range.Row)
            yield return range with { LastRow = cut.Row - 1 };
        if (cut.LastRow < range.LastRow)
            yield return range with { Row = cut.LastRow + 1 };
        if (cut.Column > range.Column)
            yield return new RangeRef(cut.Row, range.Column, cut.LastRow, cut.Column - 1);
        if (cut.LastColumn < range.LastColumn)
            yield return new RangeRef(cut.Row, cut.LastColumn + 1, cut.LastRow, range.LastColumn);
    }

    // ------------------------------------------------------------------------------------------------------------
    // Scopes

    /// <summary>Which values a rule of the sheet takes together, where a pivot table has it take rows or columns by themselves; null for all of its cells.</summary>
    public static ConditionGroups? GroupsOf(Worksheet sheet, int priority)
    {
        foreach (var table in sheet.PivotTables)
        {
            try
            {
                if (table.Root.Element(table.Main + "conditionalFormats")?.Elements().FirstOrDefault(l => Priority(l) == priority) is { } listed)
                    return Groups(listed) is var groups && groups == PivotConditionGroups.All ? null : new PivotReport(table).Groups(Areas(listed), groups == PivotConditionGroups.Rows);
            }
            catch (InvalidDataException)
            {
            }
        }
        return null;
    }

    /// <summary>Has a rule of a table be for other cells: those of a scope as a cell of the values gives it.</summary>
    public static void Set(PivotTable table, XElement listed, CellRef cell, PivotConditionScope scope, PivotConditionGroups? groups)
    {
        var report = new PivotReport(table);
        // Of a rule given to many cells only the one stays that is asked for where it is to be for cells again (measured:
        // p4, "some values: selection": B5:C7, then the scope of B5 set to what it is, leaves B5).
        var areas = scope switch { PivotConditionScope.Fields => [report.ConditionFields(cell)], PivotConditionScope.Values => [report.ConditionData(cell)], _ => report.ConditionAreas(new RangeRef(cell)) };
        listed.SetAttributeValue("scope", scope switch { PivotConditionScope.Fields => "field", PivotConditionScope.Values => "data", _ => null });
        listed.SetAttributeValue("type", groups switch { PivotConditionGroups.Rows => "row", PivotConditionGroups.Columns => "column", PivotConditionGroups.All => "all", _ => (string?)listed.Attribute("type") is null ? null : "all" });
        SetAreas(table, listed, areas);
        table.Write();
        var cells = Areas(listed).SelectMany(report.Cells).ToList();
        Place(table.Sheet, rule => Is(listed, rule) ? cells : null);
    }
}
