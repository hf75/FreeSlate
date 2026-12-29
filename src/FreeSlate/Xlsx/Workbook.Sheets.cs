using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate;

/// <summary>Sheets added, deleted, renamed, moved and copied as Excel does it.</summary>
public sealed partial class Workbook
{
    const string WorksheetType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
    const string WorksheetContent = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";

    /// <summary>The entries of the workbook part's list of sheets, by sheet, kept from before the first change of sheets.</summary>
    Dictionary<Worksheet, XElement>? sheetEntries;
    Worksheet? activeSheet;
    bool sheetsChanged;

    /// <summary>
    /// Adds an empty worksheet before or after a sheet, at the end where neither is given (Excel's Worksheets.Add puts
    /// it before the active sheet: a caller that has one gives it). It is named as Excel names it in the workbook's
    /// language: the word for a sheet and the smallest number no sheet has (measured: Tabelle2 beside Tabelle1,
    /// Tabelle3 and Tabelle10) and no sheet was given before while the workbook was open (measured: Tabelle5 after
    /// Tabelle4 was added and deleted).
    /// </summary>
    public Worksheet AddSheet(Worksheet? before = null, Worksheet? after = null)
    {
        var index = Place(before, after, false);
        CheckStructure();
        return Add(NextName(SheetWord()), index);
    }

    /// <summary>How many sheets were named by each word.</summary>
    Dictionary<string, int>? sheetsNamed;

    /// <summary>The name of the next sheet of a kind: a word and a number.</summary>
    internal string NextName(string word)
    {
        sheetsNamed ??= [];
        // The sheet a new workbook begins with was counted, however it is called by now.
        if (!sheetsNamed.TryGetValue(word, out var number))
            number = New && word == SheetWord() ? Math.Max(1, begunWith) : 0;
        string name;
        do
            name = word + (++number).ToString(CultureInfo.InvariantCulture);
        while (Sheet(name) != null);
        sheetsNamed[word] = number;
        return name;
    }

    /// <summary>How many sheets a new workbook began with.</summary>
    int begunWith;

    /// <summary>Adds an empty worksheet of a name before or after a sheet, at the end where neither is given.</summary>
    /// <exception cref="InvalidOperationException">The name is none a sheet can have, or another sheet has it.</exception>
    public Worksheet AddSheet(string name, Worksheet? before = null, Worksheet? after = null)
    {
        var index = Place(before, after, false);
        CheckSheetName(name, null);
        CheckStructure();
        return Add(name, index);
    }

    /// <summary>
    /// Adds a sheet for a dialog of a macro, as Excel 5 had them (Sheets.Add with the type of one), before or after a
    /// sheet, at the end where neither is given: a dialog with a title and the buttons OK and Cancel, to which AddControl puts
    /// others. It has no cells to write to, but a grid on which the controls stand. A program shows the dialog itself where a
    /// macro asks for it; the sheet is where it is drawn.
    /// </summary>
    public Worksheet AddDialogSheet(Worksheet? before = null, Worksheet? after = null)
    {
        var index = Place(before, after, false);
        CheckStructure();
        var (word, number) = (DialogMarkup.Word(this), 1);
        while (Sheet(word + number.ToString(CultureInfo.InvariantCulture)) != null)
            number++;
        var part = SheetParts.Free(Package, "/xl/dialogsheets/sheet", ".xml");
        SheetsChanging();
        SheetParts.Add(Package, this.part, part, DialogMarkup.Sheet(markup.Root!.Name.NamespaceName), DialogMarkup.RelationshipType, DialogMarkup.ContentType);
        var sheet = new Worksheet(this, word + number.ToString(CultureInfo.InvariantCulture), SheetKind.Dialog, SheetVisibility.Visible, part);
        sheets.Insert(index, sheet);
        sheet.Load();
        DialogMarkup.Begin(sheet);
        SheetsChanged();
        return sheet;
    }

    internal Worksheet Add(string name, int index)
    {
        var part = SheetParts.Free(Package, "/xl/worksheets/sheet", ".xml");
        var main = markup.Root!.Name.NamespaceName;
        // The margins above and below are those of the language: 0.75 inches, in German 2 cm; the columns are 8 digits wide,
        // in German 10 (measured: make, p5).
        var margin = Culture.Words.PageMargin.ToString("0.######", CultureInfo.InvariantCulture);
        var digits = Culture.Words.ColumnDigits is not 8 and var wide ? $" baseColWidth=\"{wide.ToString(CultureInfo.InvariantCulture)}\"" : "";
        var bytes = System.Text.Encoding.UTF8.GetBytes(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
            + $"<worksheet xmlns=\"{main}\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
            + $"<dimension ref=\"A1\"/><sheetViews><sheetView workbookViewId=\"0\"/></sheetViews><sheetFormatPr{digits} defaultRowHeight=\"15\"/>"
            + $"<sheetData/><pageMargins left=\"0.7\" right=\"0.7\" top=\"{margin}\" bottom=\"{margin}\" header=\"0.3\" footer=\"0.3\"/></worksheet>");
        SheetsChanging();
        SheetParts.Add(Package, this.part, part, bytes, WorksheetType, WorksheetContent);
        var sheet = new Worksheet(this, name, SheetKind.Worksheet, SheetVisibility.Visible, part);
        sheets.Insert(index, sheet);
        SheetsChanged();
        Sharing(sheet, null);
        return sheet;
    }

    /// <summary>
    /// Deletes a sheet with its cells, its drawings, notes and tables, and the names that belong to it. What refers to
    /// it becomes #REF! (measured: =Jan!A1+May!A1 is =#REF!+May!A1 as Excel saves it, which shows =#REF!A1+May!A1 until
    /// the workbook is opened anew; a name of Jan!$B$1 is #REF!, a chart's series on it #REF!); a range of sheets that
    /// begins or ends with it ends at the sheet beside it (Feb:Apr is Mar:Apr without Feb). Excel refuses to delete the
    /// last visible sheet, and every sheet of a workbook whose structure is protected.
    /// </summary>
    public void DeleteSheet(Worksheet sheet)
    {
        Check(sheet);
        CheckStructure();
        Refusals.Unshared(this);
        if (sheet.Visibility == SheetVisibility.Visible && sheets.Count(s => s.Visibility == SheetVisibility.Visible) == 1)
            throw new InvalidOperationException("A workbook must keep at least one visible sheet.");
        var module = SoundMacros == null ? null : sheet.Module;
        LoadAll();
        LinkedTexts.Keep(this);
        var filling = QueryTableParts.Filling(sheet);
        ExtendedCharts.Unhook(this, sheet);
        foreach (var table in sheet.PivotTables)
            Xlsx.Pivot.PivotCharts.Leave(table, sheet);
        Xlsx.Slicers.SlicerEdits.Deleting(sheet);
        var change = new SheetChange(SheetChangeKind.Delete, sheet, sheets.ToList()) { Tables = TablesOf(sheet) };
        var rewriter = new SheetRewriter(change);
        SheetEdits.Sheets(this, sheets.Where(s => s != sheet), rewriter);
        foreach (var name in Names.Where(n => n.Sheet == sheet).ToList())
            Names.Remove(name.Name, sheet);
        SheetEdits.Names(this, Names, rewriter);
        SheetsChanging();
        var (seen, place) = (FrontedBy(sheet), sheets.IndexOf(sheet));
        if (sheet.Part != null && Package.Relationships(part).FirstOrDefault(r => !r.External && string.Equals(r.Target, sheet.Part, StringComparison.OrdinalIgnoreCase)) is { } relationship)
            SheetParts.Remove(Package, part, relationship);
        sheets.Remove(sheet);
        if (module != null)
            Macros!.Remove(module);
        DropPivotCaches();
        SheetEdits.Charts(this, rewriter);
        ExtendedNames.Sweep(this);
        Xlsx.Pivot.SheetlessCharts.Sweep(this);
        if (change.Tables.Count > 0)
            TablesChanged();
        SheetsChanged();
        foreach (var window in seen)
            ToFront(window, Seen(place));
        Xlsx.Queries.QueryTables.Left(filling);
        QueryTableParts.Reports();
    }

    /// <summary>
    /// Renames a sheet; formulas, names and charts that refer to it name it anew, in quotes where the name needs them
    /// (measured: 'Sheet 3'!A1, 'A1'!A1, 'TRUE'!A1, 'R1C1'!A1, 'x''y'!A1, Übersicht!A1; 'Jan:Sheet 3'!A1 for a range
    /// of sheets); the places hyperlinks lead to stay as they are written. Excel refuses an empty name, one longer than
    /// 31 characters, one with : \ / ? * [ ] or an apostrophe at either end, and the name of another sheet in any case
    /// of its letters.
    /// </summary>
    public void RenameSheet(Worksheet sheet, string name)
    {
        Check(sheet);
        CheckSheetName(name, sheet);
        if (name == sheet.Name)
            return;
        CheckStructure();
        LoadAll();
        Sharing(sheet, name);
        var rewriter = new SheetRewriter(new SheetChange(SheetChangeKind.Rename, sheet, sheets.ToList()) { Name = name });
        SheetEdits.Sheets(this, sheets, rewriter);
        SheetEdits.Names(this, Names, rewriter);
        SheetEdits.Charts(this, rewriter);
        SheetEdits.PivotSources(this, sheet.Name, name);
        Xlsx.Pivot.PivotCharts.Renamed(this, sheet.Name, name);
        Consolidator.Renamed(this, sheet.Name, name);
        SheetsChanging();
        sheet.Name = name;
        SheetsChanged();
        QueryTableParts.Reports();
    }

    /// <summary>Whether a sheet can have a name.</summary>
    static bool IsSheetName([NotNullWhen(true)] string? name) =>
        name is { Length: > 0 and <= 31 } && name.AsSpan().IndexOfAny(":\\/?*[]") < 0 && name[0] != '\'' && name[^1] != '\'';

    /// <summary>Refuses a name no sheet can have, and one another sheet has.</summary>
    void CheckSheetName(string name, Worksheet? own)
    {
        ArgumentNullException.ThrowIfNull(name);
        if (!IsSheetName(name))
            throw new InvalidOperationException($"'{name}' cannot be the name of a sheet: it has to have 1 to 31 characters, none of : \\ / ? * [ ], and no apostrophe at either end.");
        if (sheets.Any(s => s != own && string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase)))
            throw new InvalidOperationException($"Another sheet is called {name} already.");
    }

    /// <summary>
    /// Moves a sheet before or after another. A range of sheets whose first sheet comes to stand behind its last ends
    /// at the sheet that stood beside the moved one (measured: Jan:Mar is Feb:Mar when Jan moves behind May, Jan:Feb
    /// when Mar moves before Jan); one whose ends keep their order takes in what stands between them now (Feb:Apr
    /// stays when Apr moves behind May).
    /// </summary>
    public void MoveSheet(Worksheet sheet, Worksheet? before = null, Worksheet? after = null)
    {
        Check(sheet);
        if (before == null && after == null)
            throw new ArgumentException("A sheet moves before or after another sheet.");
        var order = sheets.Where(s => s != sheet).ToList();
        order.Insert(PlaceIn(order, before, after, true), sheet);
        if (order.SequenceEqual(sheets))
            return;
        CheckStructure();
        LoadAll();
        var rewriter = new SheetRewriter(new SheetChange(SheetChangeKind.Move, sheet, sheets.ToList()) { After = order });
        SheetEdits.Sheets(this, sheets, rewriter);
        SheetEdits.Names(this, Names, rewriter);
        SheetEdits.Charts(this, rewriter);
        SheetsChanging();
        sheets.Clear();
        sheets.AddRange(order);
        SheetsChanged();
    }

    /// <summary>
    /// Copies a sheet, with its drawings, charts, notes and tables, before or after another sheet (at the end where
    /// neither is given), and gives the copy Excel's name for it: the sheet's name with the smallest number from 2 in
    /// brackets that no sheet has (Data (2), Data (3) for a copy of Data or of Data (2)). In the copy, references to the
    /// sheet name the copy and a range of sheets that begins or ends with it is #REF!; the names of the sheet are copied
    /// to belong to the copy, and so are the workbook's names that refer to the sheet (measured: There, Mar!$A$1:$C$5,
    /// is also a name of Mar (2) for 'Mar (2)'!$A$1:$C$5).
    /// </summary>
    public Worksheet CopySheet(Worksheet sheet, Worksheet? before = null, Worksheet? after = null)
    {
        Check(sheet);
        var index = Place(before, after, true);
        CheckStructure();
        Refusals.Unshared(this);
        var codeName = CodeNameOfCopy(sheet);
        LoadAll();
        var name = CopyName(sheet.Name);
        if (sheet.Part == null)
            throw new InvalidOperationException($"The sheet {sheet.Name} has no part to copy.");
        var part = SheetParts.Free(Package, sheet.Kind switch { SheetKind.Chart => "/xl/chartsheets/sheet", SheetKind.Dialog => "/xl/dialogsheets/sheet", SheetKind.Macro => "/xl/macrosheets/sheet", _ => "/xl/worksheets/sheet" }, ".xml");
        var bytes = sheet.HasGrid ? SheetWriter.Write(sheet, Strings) : Package.ReadBytes(sheet.Part);
        SheetsChanging();
        var type = Package.Relationships(this.part).First(r => string.Equals(r.Target, sheet.Part, StringComparison.OrdinalIgnoreCase)).Type;
        SheetParts.Add(Package, this.part, part, bytes, type, Package.ContentType(sheet.Part));
        var copies = SheetParts.CopyRelated(Package, sheet.Part, part);
        Xlsx.XmlData.XmlBindings.Renumber(this, part, copies);
        var copy = new Worksheet(this, name, sheet.Kind, sheet.Visibility, part) { Origin = sheet.Origin is { } origin ? origin with { Copied = true } : null, Key = sheet.Key };
        var tables = CopyTables(sheet, copies);
        Xlsx.Sorting.NamedViewPart.Copied(this, part, copies);
        foreach (var copied in copies.Values)
            NewTable(copied);
        var order = sheets.ToList();
        order.Insert(index, copy);
        var change = new SheetChange(SheetChangeKind.Copy, sheet, order) { Copy = copy, Tables = tables };
        var rewriter = new SheetRewriter(change);
        if (copy.HasGrid)
        {
            copy.Load();
            Unselect(copy);
            // Custom views know nothing of a sheet made after them (measured).
            copy.Sections.RemoveAll(s => s.Name == "customSheetViews");
            SingleMerges(copy);
            // Nothing is ignored for the cells of a copy (measured).
            if (copy.Sections.RemoveAll(s => s.Name == "ignoredErrors") > 0)
                copy.MarkupChanged();
            // Entries of the metadata that were made while the copy was written are not in the file: they are asked for anew.
            foreach (var (key, extra) in copy.Extras.Where(e => Metadata.IsAdded(e.Value.CellMetadata, e.Value.ValueMetadata)).ToList())
                copy.Extras[key] = extra with { CellMetadata = 0, ValueMetadata = 0 };
            copy.Touch();
        }
        CopyModule(sheet, copy, codeName);
        SheetEdits.Sheets(this, [copy], rewriter);
        var charts = copies.Values.Where(p => p.StartsWith("/xl/charts/chart", StringComparison.OrdinalIgnoreCase)).ToList();
        SheetEdits.Charts(this, rewriter, charts);
        Xlsx.Pivot.PivotCharts.Renamed(this, sheet.Name, name, null, charts);
        ObjectEdits.Renumber(copy);
        ObjectEdits.Formulas([copy], (parsed, _) => rewriter.Name(parsed));
        ExtendedNames.Copy(this, copies.Values, r => FormulaParser.TryParse(r, 0, 0) is { } parsed && rewriter.Name(parsed) is { } made ? FormulaWriter.Write(made, 0, 0) : null);
        // The names of the sheet, and the workbook's that refer to it, to a table or to such names, belong to the copy
        // too, with all they say besides their formula; in them the names copied are named with the copy (measured: a
        // name of Sales[Qty] is copied along with any sheet, naming the copy's table where the sheet holds Sales; the
        // hidden _FilterDatabase stays hidden; Global5, =Global6, is 'Sheet2 (2)'!Global6 for a copy of Sheet2 where
        // Global6 is Sheet2!$B$1).
        var own = Names.Where(n => n.Sheet == sheet).ToList();
        // The hidden names by which the data model finds its tables stay alone (measured).
        var touching = Names.Where(n => n.Sheet == null && !ExtendedNames.Is(n.Name) && !Xlsx.Model.ModelParts.IsPlace(n) && n.Parts is { } parts && (SheetRewriter.Names(parts, sheet, sheets) || Mentions.Of(parts).Tables)).ToList();
        var named = new HashSet<string>(touching.Select(n => n.Name), StringComparer.OrdinalIgnoreCase);
        for (var grown = true; grown;)
        {
            var more = Names.Where(n => n.Sheet == null && !named.Contains(n.Name) && n.Parts is { } parts && Mentions.Of(parts).Names.Any(named.Contains)).ToList();
            touching.AddRange(more);
            named.UnionWith(more.Select(n => n.Name));
            grown = more.Count > 0;
        }
        named.UnionWith(own.Select(n => n.Name));
        var qualifier = new NameQualifier(named, copy);
        foreach (var defined in own.Concat(touching))
        {
            if (Names.Find(defined.Name, copy) is { Sheet: not null })
                continue;
            var formula = defined.Parts is { } parts ? rewriter.Name(parts) ?? parts : null;
            var text = formula == null ? defined.Text
                : qualifier.Rewrite(formula) is { } qualified ? FormulaWriter.Write(qualified, 0, 0)
                : ReferenceEquals(formula, defined.Parts) ? defined.Text : FormulaWriter.Write(formula, 0, 0);
            Names.Load(new DefinedName(defined.Name, copy, text) { Markup = defined.Markup, Hidden = defined.Hidden });
        }
        sheets.Insert(index, copy);
        if (tables.Count > 0)
            TablesChanged();
        SheetsChanged();
        QueryTableParts.Copied(copy);
        Xlsx.Slicers.SlicerEdits.Copied(sheet, copy, copies);
        return copy;
    }

    /// <summary>
    /// The copies' tables get ids of their own, the next after the workbook's highest, and names: the name with a number
    /// one above the new id behind it (measured: Sales gives Sales3 beside one table; Table1 to Table4 give Table16,
    /// Table27, Table38 and Table49 beside four).
    /// </summary>
    Dictionary<string, string> CopyTables(Worksheet sheet, Dictionary<string, string> copies)
    {
        // In the order the sheet lists its tables.
        var listed = new List<string>();
        if (sheet.Part != null && sheet.Sections.Find(s => s.Name == "tableParts")?.Markup is { } markup && SheetMarkup.Parse(markup) is { } parts)
        {
            var relationships = Package.Relationships(sheet.Part);
            foreach (var reference in parts.Elements().Select(e => e.Attributes().FirstOrDefault(a => a.Name.LocalName == "id")?.Value))
            {
                if (relationships.FirstOrDefault(r => r.Id == reference) is { } relationship)
                    listed.Add(relationship.Target);
            }
        }
        var renamed = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var names = Tables.Select(t => t.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var id = Math.Max(TableMaker.NextId(this), Xlsx.XmlData.XmlBindings.HighestCell(Package, copies[sheet.Part!]) + 1) - 1;
        foreach (var (original, made) in copies.Where(c => c.Key.Contains("/tables/", StringComparison.OrdinalIgnoreCase))
                     .OrderBy(c => listed.IndexOf(c.Key) is >= 0 and var at ? at : int.MaxValue))
        {
            var document = Package.ReadXml(made);
            var root = document.Root!;
            var old = (string?)root.Attribute("displayName") ?? (string?)root.Attribute("name") ?? "Table";
            var number = ++id + 1;
            while (names.Contains(old + number.ToString(CultureInfo.InvariantCulture)))
                number++;
            var name = old + number.ToString(CultureInfo.InvariantCulture);
            names.Add(name);
            root.SetAttributeValue("id", id);
            root.SetAttributeValue("name", name);
            root.SetAttributeValue("displayName", name);
            Package.Replace(made, PackageParts.Bytes(document));
            renamed[old] = name;
        }
        return renamed;
    }

    /// <summary>
    /// Pivot caches no pivot table uses any more go with the last of their tables (measured: deleting the sheet of the
    /// only pivot table takes its cache, and the source it names, out of the workbook).
    /// </summary>
    void DropPivotCaches()
    {
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        // Those without a sheet belong to the workbook itself.
        foreach (var owner in sheets.Where(s => s.Part != null).Select(s => s.Part!).Append(part))
        {
            foreach (var table in Package.Relationships(owner).Where(r => r.Is("pivotTable") && !r.External && Package.Exists(r.Target)))
                used.UnionWith(Package.Relationships(table.Target).Where(r => r.Is("pivotCacheDefinition") && !r.External).Select(r => r.Target));
        }
        var root = markup.Root!;
        var main = root.Name.Namespace;
        foreach (var relationship in Package.Relationships(part).Where(r => r.Is("pivotCacheDefinition") && !r.External && !used.Contains(r.Target)).ToList())
        {
            // A cache slicers still show stays with them.
            if (Package.Exists(relationship.Target) && CacheOf(relationship.Target) is var cache && Xlsx.Slicers.SlicerSync.Keeps(cache))
            {
                ListPivotCache(cache);
                continue;
            }
            root.Element(main + "pivotCaches")?.Elements(main + "pivotCache")
                .Where(e => e.Attributes().Any(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None && a.Value == relationship.Id)).Remove();
            if (KeptCacheEntry(relationship.Id) != null)
                ChangeExtensions(e => Xlsx.Slicers.SlicerParts.Unlist(e, relationship.Id));
            SheetParts.Remove(Package, part, relationship);
        }
        if (root.Element(main + "pivotCaches") is { HasElements: false } caches)
            caches.Remove();
    }

    /// <summary>A copy has no merged ranges of a single cell (measured: Excel's copy leaves out a merge of A6 alone).</summary>
    static void SingleMerges(Worksheet sheet)
    {
        if (sheet.Sections.Find(s => s.Name == "mergeCells") is not { Markup: { } markup } section || SheetMarkup.Parse(markup) is not { } element)
            return;
        var single = element.Elements().Where(e => (string?)e.Attribute("ref") is { } text && RangeRef.TryParse(text, out var range) && range.IsSingleCell).ToList();
        if (single.Count == 0)
            return;
        single.Remove();
        if (!element.HasElements)
            sheet.Sections.Remove(section);
        else
        {
            if (element.Attribute("count") != null)
                element.SetAttributeValue("count", element.Elements().Count());
            section.Markup = element.ToString(SaveOptions.DisableFormatting);
        }
        sheet.MarkupChanged();
        sheet.Touch();
    }

    /// <summary>A copy is not selected along with the sheet it was copied from.</summary>
    static void Unselect(Worksheet sheet)
    {
        foreach (var section in sheet.Sections.Where(s => s.Name == "sheetViews"))
        {
            if (section.Markup is { } markup && markup.Contains("tabSelected", StringComparison.Ordinal) && SheetMarkup.Parse(markup) is { } element)
            {
                foreach (var view in element.Descendants().Where(e => e.Name.LocalName == "sheetView"))
                    view.SetAttributeValue("tabSelected", null);
                section.Markup = element.ToString(SaveOptions.DisableFormatting);
            }
        }
        sheet.Touch();
    }

    /// <summary>The name Excel gives a copy: the name without a number in brackets, then the smallest number from 2 free.</summary>
    string CopyName(string name) => CopyName(name, n => Sheet(n) != null);

    static string CopyName(string name, Func<string, bool> isTaken)
    {
        var stem = name;
        if (stem.EndsWith(')') && stem.LastIndexOf(" (", StringComparison.Ordinal) is > 0 and var open
            && int.TryParse(stem.AsSpan(open + 2, stem.Length - open - 3), NumberStyles.None, CultureInfo.InvariantCulture, out _))
            stem = stem[..open];
        for (var n = 2; ; n++)
        {
            var suffix = $" ({n.ToString(CultureInfo.InvariantCulture)})";
            var candidate = (stem.Length + suffix.Length > 31 ? stem[..(31 - suffix.Length)] : stem) + suffix;
            if (!isTaken(candidate))
                return candidate;
        }
    }

    /// <summary>The word Excel names new sheets with in the workbook's language.</summary>
    string SheetWord() => SheetWord(Culture);

    /// <summary>What a new sheet is called in a language, before its number.</summary>
    internal static string SheetWord(Culture culture) => culture.Language.Sheet;

    Dictionary<string, string> TablesOf(Worksheet sheet) =>
        Tables.Where(t => t.Sheet == sheet).ToDictionary(t => t.Name, t => t.Name, StringComparer.OrdinalIgnoreCase);

    void Check(Worksheet sheet)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        if (!sheets.Contains(sheet))
            throw new ArgumentException($"The sheet {sheet.Name} is not one of this workbook's.", nameof(sheet));
    }

    void CheckStructure()
    {
        var root = markup.Root!;
        if (root.Element(root.Name.Namespace + "workbookProtection")?.Attribute("lockStructure")?.Value is "1" or "true")
            throw new InvalidOperationException("The workbook's structure is protected: its sheets cannot be added, deleted, renamed, moved or copied.");
    }

    /// <summary>
    /// The place a sheet goes to: before one sheet or after another, at the end where neither is given. A sheet added
    /// goes right after the sheet given; one copied or moved after a sheet goes by the tabs Excel shows: behind the tab
    /// of the sheet (of the last visible sheet before it where it is hidden), before the next visible sheet, or right
    /// behind the last visible sheet where none follows (measured: a copy of Visible after Visible comes behind Hidden
    /// and VeryHidden, before Chart, but before a hidden METADATA at the end; a copy of a hidden sheet after it comes
    /// before it; a sheet moved after the last of hidden sheets stays first; one added after a hidden last sheet is last).
    /// </summary>
    int Place(Worksheet? before, Worksheet? after, bool tabs) => PlaceIn(sheets.ToList(), before, after, tabs);

    int PlaceIn(List<Worksheet> order, Worksheet? before, Worksheet? after, bool tabs)
    {
        if (before != null && after != null)
            throw new ArgumentException("A sheet goes before one sheet or after another, not both.");
        if (before != null)
        {
            Check(before);
            return order.IndexOf(before) is >= 0 and var at ? at : throw new ArgumentException("A sheet cannot go before itself.", nameof(before));
        }
        if (after == null)
            return order.Count;
        Check(after);
        var place = order.IndexOf(after) is >= 0 and var found ? found : throw new ArgumentException("A sheet cannot go after itself.", nameof(after));
        if (!tabs)
            return place + 1;
        var visible = new List<int>();
        for (var i = 0; i < order.Count; i++)
        {
            if (order[i].Visibility == SheetVisibility.Visible)
                visible.Add(i);
        }
        var tab = visible.Count(i => i <= place) - 1;
        return tab + 1 < visible.Count ? visible[tab + 1] : visible.Count > 0 ? visible[^1] + 1 : 0;
    }

    void LoadAll()
    {
        foreach (var sheet in sheets)
            sheet.Load();
    }

    /// <summary>Keeps the workbook part's entries of the sheets before the first change, and the sheet in front.</summary>
    void SheetsChanging()
    {
        // The names are read now, while their sheets are found by the places the file gives.
        _ = Names.Count;
        if (sheetEntries != null)
            return;
        var root = markup.Root!;
        var main = root.Name.Namespace;
        var entries = root.Element(main + "sheets")?.Elements(main + "sheet").ToList() ?? [];
        fronts = Fronts();
        sheetEntries = [];
        for (var i = 0; i < Math.Min(entries.Count, sheets.Count); i++)
            sheetEntries[sheets[i]] = entries[i];
        var front = root.Element(main + "bookViews")?.Element(main + "workbookView")?.Attribute("activeTab")?.Value is { } tab
                    && int.TryParse(tab, out var index) ? index : 0;
        activeSheet = (uint)front < (uint)sheets.Count ? sheets[front] : null;
    }

    void SheetsChanged()
    {
        sheetsChanged = true;
        // Every window has a view of a sheet that came.
        for (var window = 1; window < WindowElements.Count; window++)
        {
            foreach (var sheet in sheets.Where(s => sheetEntries?.ContainsKey(s) != true))
                sheet.AddView(window, false);
        }
        SheetsVersion++;
        FormulasChanged = true;
        if (Names.Any(n => n.Sheet != null))
            NamesChanged();
        Edited();
    }

    /// <summary>Writes the list of sheets into the workbook part's markup where sheets changed.</summary>
    bool WriteSheets()
    {
        if (!sheetsChanged || sheetEntries == null)
            return false;
        var root = markup.Root!;
        var main = root.Name.Namespace;
        var list = root.Element(main + "sheets");
        if (list == null)
            root.AddFirst(list = new XElement(main + "sheets"));
        XNamespace relationships = list.Elements(main + "sheet").SelectMany(e => e.Attributes()).FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Name.Namespace
                                   ?? "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var ids = sheetEntries.Values.Select(e => int.TryParse((string?)e.Attribute("sheetId"), out var id) ? id : 0).DefaultIfEmpty(0).Max();
        var written = new List<XElement>();
        foreach (var sheet in sheets)
        {
            if (!sheetEntries.TryGetValue(sheet, out var entry))
            {
                var relationship = Package.Relationships(part).First(r => string.Equals(r.Target, sheet.Part, StringComparison.OrdinalIgnoreCase));
                entry = new XElement(main + "sheet", new XAttribute("name", sheet.Name), new XAttribute("sheetId", ++ids), new XAttribute(relationships + "id", relationship.Id));
                sheetEntries[sheet] = entry;
            }
            entry.SetAttributeValue("name", sheet.Name);
            entry.SetAttributeValue("state", sheet.Visibility switch { SheetVisibility.Hidden => "hidden", SheetVisibility.VeryHidden => "veryHidden", _ => null });
            written.Add(entry);
        }
        list.ReplaceNodes(written);
        PutFronts(Fronts());
        if (root.Element(main + "bookViews")?.Element(main + "workbookView") is { } view)
        {
            var front = activeSheet != null && sheets.IndexOf(activeSheet) is >= 0 and var at ? at
                : Math.Min(int.TryParse((string?)view.Attribute("activeTab"), out var tab) ? tab : 0, sheets.Count - 1);
            view.SetAttributeValue("activeTab", front == 0 ? null : front);
            if (int.TryParse((string?)view.Attribute("firstSheet"), out var first) && first >= sheets.Count)
                view.SetAttributeValue("firstSheet", null);
        }
        return true;
    }

    /// <summary>
    /// The differential formats as the part of the formats writes them, in order: what tells two formats by condition
    /// alike by what they set rather than by their numbers.
    /// </summary>
    internal List<string> DifferentialMarkup()
    {
        var list = new List<string>();
        if (StylesPart is not { } name)
            return list;
        var formats = Package.ReadXml(name).Root!.Elements().FirstOrDefault(e => e.Name.LocalName == "dxfs");
        foreach (var format in formats?.Elements().Where(e => e.Name.LocalName == "dxf") ?? [])
        {
            var copy = new XElement(format);
            copy.DescendantsAndSelf().Attributes().Where(a => a.IsNamespaceDeclaration).Remove();
            list.Add(copy.ToString(SaveOptions.DisableFormatting));
        }
        return list;
    }
}
