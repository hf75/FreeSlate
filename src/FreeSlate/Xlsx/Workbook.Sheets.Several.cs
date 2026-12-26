using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate;

// Several sheets copied at once, as Excel does it for tabs that are selected together, and sheets that go to other workbooks.
public sealed partial class Workbook
{
    /// <summary>
    /// Copies sheets before or after another (to the end where neither is given), one behind the other in the order of their tabs. A copy refers to the copies of the others, not to the sheets
    /// themselves, which is what makes it another thing than copying one after the other (measured: Second and Third, which holds =Second!A1+A1, give 'Third (2)' with ='Second (2)'!A1+A1).
    /// Sheets of another workbook are copied from there (<see cref="TakeSheets"/>).
    /// </summary>
    /// <returns>The copies in the order of the tabs.</returns>
    public IReadOnlyList<Worksheet> CopySheets(IReadOnlyList<Worksheet> originals, Worksheet? before = null, Worksheet? after = null)
    {
        var ordered = InOrder(originals);
        CheckStructure();
        var copies = new Dictionary<Worksheet, Worksheet>();
        Worksheet? last = null;
        foreach (var sheet in ordered)
            copies[sheet] = last = last == null ? CopySheet(sheet, before, after) : CopySheet(sheet, after: last);
        if (copies.Count > 1)
        {
            var rewriter = new SheetsReplaced(this, copies);
            SheetEdits.Sheets(this, copies.Values, rewriter);
            SheetEdits.Names(this, Names.Where(n => n.Sheet is { } own && copies.ContainsValue(own)), rewriter);
            foreach (var copy in copies.Values.Where(c => c.Part != null))
            {
                var parts = SheetParts.Reachable(Package, copy.Part!, null).ToList();
                var charts = parts.Where(p => p.StartsWith("/xl/charts/chart", StringComparison.OrdinalIgnoreCase)).ToList();
                SheetEdits.Charts(this, rewriter, charts);
                foreach (var (original, copied) in copies)
                    Xlsx.Pivot.PivotCharts.Renamed(this, original.Name, copied.Name, null, charts);
                ExtendedNames.Copy(this, parts, r => FormulaParser.TryParse(r, 0, 0) is { } parsed && rewriter.Name(parsed) is { } made ? FormulaWriter.Write(made, 0, 0) : null);
            }
            ExtendedNames.Sweep(this);
            // What controls, texts of cells and pictures of cells name, too (measured: the box of Two linked to One!$C$1 is linked to 'One (2)'!$C$1 in Two (2)).
            ObjectEdits.Formulas(copies.Values, (parsed, _) => rewriter.Name(parsed));
            Edited();
        }
        return [.. copies.Values];
    }

    /// <summary>Sheets of this workbook in the order of their tabs, each once.</summary>
    List<Worksheet> InOrder(IReadOnlyList<Worksheet> originals)
    {
        ArgumentNullException.ThrowIfNull(originals);
        if (originals.Count == 0)
            throw new ArgumentException("There are no sheets to copy.", nameof(originals));
        foreach (var sheet in originals)
            Check(sheet);
        return [.. originals.Distinct().OrderBy(sheets.IndexOf)];
    }

    /// <summary>The parts of the charts on sheets.</summary>
    IEnumerable<string> ChartsOf(IEnumerable<Worksheet> from) => from.Where(s => s.Part != null).SelectMany(s => SheetParts.Reachable(Package, s.Part!, null)).Where(p => p.StartsWith("/xl/charts/chart", StringComparison.OrdinalIgnoreCase)).Distinct();

    /// <summary>Has a rewriter write what the charts, controls, texts and pictures of cells on sheets name.</summary>
    void Pictured(IReadOnlyCollection<Worksheet> on, BookRewriter rewriter)
    {
        SheetEdits.Charts(this, rewriter, ChartsOf(on));
        ObjectEdits.Formulas(on, (parsed, _) => rewriter.Name(parsed));
    }

    // ---------------------------------------------------------------- to a new workbook

    /// <summary>
    /// Copies sheets into a workbook of their own, as Excel does it where a copy is given no place: with their formats, tables, drawings and charts, the code behind them where there is any, and the
    /// theme. A formula or a name that refers to a sheet that stays behind reads it in this workbook from then on (measured: =More!A1+A1 is =[Book1.xlsx]More!A1+A1, and a range of sheets that is not
    /// there whole is #REF!). Along come the names that refer to a sheet copied, those that name no sheet at all, and of the others those the sheets use.
    /// </summary>
    /// <param name="originals">The sheets, of which at least one shows.</param>
    /// <param name="name">What formulas call this workbook by where it lies in no file yet; "Book1", or that in the workbook's language, where nothing is given.</param>
    /// <returns>The new workbook, which was never saved.</returns>
    /// <exception cref="InvalidOperationException">All of the sheets are hidden.</exception>
    public Workbook CopySheetsToNew(IReadOnlyList<Worksheet> originals, string? name = null)
    {
        var ordered = InOrder(originals);
        if (!ordered.Exists(s => s.Visibility == SheetVisibility.Visible))
            throw new InvalidOperationException("A workbook needs a sheet that shows: hidden ones alone are not copied into a new one.");
        var made = Apart(ordered, name);
        made.SelectSheets([made.sheets.First(s => s.Visibility == SheetVisibility.Visible)]);
        for (var i = 0; i < ordered.Count; i++)
        {
            // Code comes along with the sheet it stands behind; without any the workbook has no project (measured).
            if (ordered[i].Module is { } module && !string.IsNullOrWhiteSpace(module.Code))
                made.CopyModule(ordered[i], made.sheets[i], made.CodeNameOfCopy(ordered[i]));
        }
        return made;
    }

    /// <summary>
    /// Moves sheets into a workbook of their own: <see cref="CopySheetsToNew"/>, after which they are gone here, and what refers to them reads them there (measured: =Two!A1 is =[Book2]Two!A1, and so is
    /// a name that stands for such a cell).
    /// </summary>
    /// <param name="originals">The sheets; one that shows has to stay.</param>
    /// <param name="name">What formulas call this workbook by where it lies in no file yet.</param>
    /// <param name="newName">What formulas call the new workbook by.</param>
    /// <exception cref="InvalidOperationException">No sheet that shows would stay, or all of the sheets are hidden, or the workbook's structure is protected.</exception>
    public Workbook MoveSheetsToNew(IReadOnlyList<Worksheet> originals, string? name = null, string? newName = null)
    {
        var ordered = InOrder(originals);
        CheckStructure();
        CheckOneStays(ordered);
        var made = CopySheetsToNew(ordered, name);
        LeadAway(ordered, made, newName ?? Culture.Info.NewBook + "2", made.sheets);
        return made;
    }

    void CheckOneStays(List<Worksheet> gone)
    {
        if (!sheets.Exists(s => s.Visibility == SheetVisibility.Visible && !gone.Contains(s)))
            throw new InvalidOperationException("A workbook must keep at least one visible sheet.");
    }

    /// <summary>Takes sheets away that are in another workbook now: what refers to them here reads them there.</summary>
    /// <param name="gone">The sheets.</param>
    /// <param name="there">The other workbook.</param>
    /// <param name="name">What it is called where it lies in no file.</param>
    /// <param name="others">The sheets there, in the same order.</param>
    void LeadAway(List<Worksheet> gone, Workbook there, string name, IReadOnlyList<Worksheet> others)
    {
        LoadAll();
        var stay = sheets.Where(s => !gone.Contains(s)).ToList();
        var called = gone.Select((s, i) => (s.Name, Other: others[i].Name)).ToDictionary(p => p.Name, p => p.Other, StringComparer.OrdinalIgnoreCase);
        using (Reading(there))
        {
            var rewriter = new SheetsAbroad(this, gone.Contains, prefix => By(there.FileName ?? name, prefix.First == null ? prefix : new SheetPrefix("", null, called[prefix.First], prefix.Last == null ? null : called[prefix.Last])));
            SheetEdits.Sheets(this, stay, rewriter);
            SheetEdits.Names(this, Names.Where(n => n.Sheet is not { } own || !gone.Contains(own)), rewriter);
            Pictured(stay, rewriter);
            foreach (var sheet in stay.Where(s => s.HasCells))
                ReadLinked(sheet, new RangeRef(0, 0, Grid.Rows - 1, Grid.Columns - 1));
        }
        var modules = SoundMacros == null ? [] : gone.Select(s => s.Module).OfType<Vba.VbaModule>().ToList();
        Discard(gone);
        foreach (var module in modules)
            Macros!.Remove(module);
    }

    /// <summary>Has links that come in now find their values in a workbook that is at hand, until the result is disposed of.</summary>
    Opener Reading(Workbook book) => new(this, book);

    readonly struct Opener : IDisposable
    {
        readonly Workbook book;
        readonly Func<string, Workbook?>? before;

        public Opener(Workbook book, Workbook other)
        {
            (this.book, before) = (book, book.LinkOpener);
            book.LinkOpener = _ => other;
        }

        public void Dispose() => book.LinkOpener = before;
    }

    /// <summary>Takes sheets out that nothing refers to any more.</summary>
    void Discard(IReadOnlyCollection<Worksheet> gone)
    {
        var filling = gone.SelectMany(QueryTableParts.Filling).Distinct().ToList();
        foreach (var name in Names.Where(n => n.Sheet is { } own && gone.Contains(own)).ToList())
            Names.Remove(name.Name, name.Sheet);
        SheetsChanging();
        foreach (var sheet in gone)
        {
            if (sheet.Part != null && Package.Relationships(part).FirstOrDefault(r => !r.External && string.Equals(r.Target, sheet.Part, StringComparison.OrdinalIgnoreCase)) is { } relationship)
                SheetParts.Remove(Package, part, relationship);
            sheets.Remove(sheet);
        }
        DropPivotCaches();
        ExtendedNames.Sweep(this);
        FreeSlate.Xlsx.Pivot.SheetlessCharts.Sweep(this);
        TablesChanged();
        SheetsChanged();
        FreeSlate.Xlsx.Queries.QueryTables.Left(filling);
        QueryTableParts.Reports();
    }

    /// <summary>
    /// Sheets in a workbook of their own: the file of this one opened anew, without all else. What has no place in another workbook stays behind too: what this one says of itself, the views of its users, whom it is shared with.
    /// </summary>
    /// <param name="ordered">The sheets in the order of their tabs.</param>
    /// <param name="name">What formulas call this workbook by where it lies in no file.</param>
    Workbook Apart(List<Worksheet> ordered, string? name)
    {
        var made = Open(FileOf(".xlsx", null));
        (made.Culture, made.Clock) = (Culture, Clock);
        if (made.IsShared)
            made.StopSharing();
        var kept = ordered.ConvertAll(s => made.sheets[sheets.IndexOf(s)]);
        var root = made.markup.Root!;
        var main = root.Name.Namespace;
        foreach (var element in new[] { "fileSharing", "workbookProtection", "customWorkbookViews" })
            root.Element(main + element)?.Remove();
        root.Descendants().Where(e => e.Name.LocalName == "absPath").Select(e => e.Ancestors().FirstOrDefault(a => a.Name.LocalName == "AlternateContent") ?? e).ToList().ForEach(e => e.Remove());
        made.partChanged = true;
        foreach (var relationship in made.Package.Relationships(made.part).Where(r => r.Is("customXml") && !r.External).ToList())
            SheetParts.Remove(made.Package, made.part, relationship);
        made.SetProperties(new DocumentProperties { Title = "", Subject = "", Author = "", Keywords = "", Comments = "", Category = "", Status = "", Manager = "", Company = "", Created = (Clock?.Invoke() ?? DateTime.Now).ToUniversalTime() });
        foreach (var property in made.CustomProperties.Keys.ToList())
            made.SetCustomProperty(property, null);
        foreach (var sheet in kept)
        {
            sheet.Load();
            sheet.ProtectsUsersOnly = true;
            if (sheet.Sections.RemoveAll(s => s.Name == "customSheetViews") > 0)
                sheet.MarkupChanged();
            Unselect(sheet);
        }

        // The names anything on the sheets uses, and those that use these.
        var everywhere = new NamesUsed();
        SheetEdits.Sheets(made, kept, everywhere);
        made.Pictured(kept, everywhere);
        for (var grown = -1; grown < everywhere.Names.Count;)
        {
            grown = everywhere.Names.Count;
            foreach (var defined in made.Names.Where(n => n.Sheet == null ? everywhere.Names.Contains(n.Name) : kept.Contains(n.Sheet)))
            {
                if (defined.Parts is { } parts)
                    everywhere.Names.UnionWith(Mentions.Of(parts).Names);
            }
        }
        var left = made.sheets.Where(s => !kept.Contains(s)).ToHashSet();
        foreach (var defined in made.Names.Where(n => n.Sheet == null && !everywhere.Names.Contains(n.Name) && n.Parts is { } parts && Mentions.Of(parts).Sheets is { Count: > 0 }
                     && !kept.Exists(s => SheetRewriter.Names(parts, s, made.sheets))).ToList())
            made.Names.Remove(defined.Name);

        using (made.Reading(this))
        {
            var rewriter = new SheetsAbroad(made, left.Contains, prefix => made.By(FileName ?? name ?? Culture.Info.NewBook + "1", prefix));
            SheetEdits.Sheets(made, kept, rewriter);
            SheetEdits.Names(made, made.Names.Where(n => n.Sheet is not { } own || !left.Contains(own)), rewriter);
            made.Pictured(kept, rewriter);
            foreach (var sheet in kept.Where(s => s.HasCells))
                made.ReadLinked(sheet, new RangeRef(0, 0, Grid.Rows - 1, Grid.Columns - 1));
            made.LeadMacros(this, kept, name);
        }
        made.Discard(left);
        made.LoadAll();
        return made;
    }

    /// <summary>Macros assigned to shapes and buttons stay in the workbook these come from, but for those behind the sheets themselves: [0]!Report is [1]!Report.</summary>
    void LeadMacros(Workbook from, List<Worksheet> kept, string? name)
    {
        if (from.SoundMacros == null)
            return;
        var own = kept.Select(s => s.CodeName).OfType<string>().ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var place in kept.Where(s => s.Part != null).SelectMany(s => SheetParts.Reachable(Package, s.Part!, null)).Where(HasPlaces).Distinct().ToList())
        {
            var text = System.Text.Encoding.UTF8.GetString(Package.ReadBytes(place));
            var led = AssignedMacro().Replace(text, m => own.Contains(m.Groups[2].Value.Split('.')[0]) ? m.Value : $"{m.Groups[1].Value}[{By(from.FileName ?? name ?? Culture.Info.NewBook + "1", new SheetPrefix("", null, null, null)).Book}]!{m.Groups[2].Value}");
            if (led != text)
                Package.Replace(place, System.Text.Encoding.UTF8.GetBytes(led));
        }
    }

    [GeneratedRegex("(macro=\"|fmlaMacro=\"|<x:FmlaMacro>)\\[0\\]!([^\"<!]+)")]
    private static partial Regex AssignedMacro();

    // ---------------------------------------------------------------- to a workbook that is there

    /// <summary>
    /// Copies sheets of another workbook before or after a sheet of this one (to the end where neither is given), one behind the other in the order of their tabs, with all <see cref="CopySheetsToNew"/> copies. A name another
    /// sheet or table has here already gets a number ("Data (2)", Sales3); what the sheets' formulas read of this workbook they read as its own from then on. A name this workbook has too, but for something else, becomes
    /// one of the sheet's own; where several sheets are copied together it is that of this workbook from then on (measured). Cells nobody formatted, and named styles this workbook has, look as they do here.
    /// </summary>
    /// <param name="originals">The sheets, all of one workbook.</param>
    /// <param name="before">The sheet they go before.</param>
    /// <param name="after">The sheet they go after.</param>
    /// <param name="name">What formulas call the other workbook by where it lies in no file yet.</param>
    /// <returns>The copies in the order of the tabs.</returns>
    /// <exception cref="InvalidOperationException">The structure of this workbook is protected.</exception>
    public IReadOnlyList<Worksheet> TakeSheets(IReadOnlyList<Worksheet> originals, Worksheet? before = null, Worksheet? after = null, string? name = null)
    {
        ArgumentNullException.ThrowIfNull(originals);
        if (originals.Count > 0 && originals[0].Workbook == this)
            return CopySheets(originals, before, after);
        var index = Place(before, after, true);
        CheckStructure();
        Refusals.Unshared(this);
        var from = originals.Count > 0 ? originals[0].Workbook : this;
        var ordered = from.InOrder(originals);
        var codeNames = ordered.ConvertAll(CodeNameOfCopy);
        var apart = from.Apart(ordered, name);
        LoadAll();
        var made = Transplant(apart, index, from.LinkOpener);
        for (var i = 0; i < made.Count; i++)
        {
            if (ordered[i].Module is { } module && !string.IsNullOrWhiteSpace(module.Code))
                CopyModule(ordered[i], made[i], codeNames[i]);
            else
                made[i].SetCodeName(null);
        }
        return made;
    }

    /// <summary>
    /// Moves sheets of another workbook before or after a sheet of this one: <see cref="TakeSheets"/>, after which they are gone there, and what refers to them there reads them here. The last sheet of a workbook can move too: the
    /// workbook has none then and is of no use any more; Excel closes it.
    /// </summary>
    /// <param name="originals">The sheets, all of one workbook.</param>
    /// <param name="before">The sheet they go before.</param>
    /// <param name="after">The sheet they go after.</param>
    /// <param name="name">What formulas call the other workbook by where it lies in no file yet.</param>
    /// <param name="ownName">What formulas call this one by.</param>
    /// <returns>The sheets as they are here, in the order of the tabs.</returns>
    public IReadOnlyList<Worksheet> MoveSheetsHere(IReadOnlyList<Worksheet> originals, Worksheet? before = null, Worksheet? after = null, string? name = null, string? ownName = null)
    {
        var from = originals is [{ } first, ..] ? first.Workbook : throw new ArgumentException("There are no sheets to move.", nameof(originals));
        if (from == this)
            throw new ArgumentException("The sheets are in this workbook already.", nameof(originals));
        var ordered = from.InOrder(originals);
        from.CheckStructure();
        Refusals.Unshared(from);
        var made = TakeSheets(ordered, before, after, name);
        if (from.sheets.Exists(s => s.Visibility == SheetVisibility.Visible && !ordered.Contains(s)))
            from.LeadAway(ordered, this, ownName ?? Culture.Info.NewBook + "2", made);
        return made;
    }

    /// <summary>Takes the sheets of a workbook that holds nothing else over into this one.</summary>
    /// <param name="from">The workbook, which is of no use afterwards.</param>
    /// <param name="index">The place of the first.</param>
    /// <param name="opener">What opened the workbooks the sheets' formulas name: one of these may be this one.</param>
    List<Worksheet> Transplant(Workbook from, int index, Func<string, Workbook?>? opener)
    {
        SheetsChanging();
        // The names of sheets and tables first: the formulas follow there, where nothing else is.
        var taken = sheets.Select(s => s.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var sheet in from.sheets.Where(s => !taken.Contains(s.Name)))
            taken.Add(sheet.Name);
        var free = from.sheets.Where(s => Sheet(s.Name) == null).ToHashSet();
        foreach (var sheet in from.sheets.Where(s => !free.Contains(s)).ToList())
        {
            var named = CopyName(sheet.Name, n => taken.Contains(n) || from.Sheet(n) is { } other && other != sheet);
            taken.Add(named);
            from.RenameSheet(sheet, named);
        }
        var tables = Tables.Select(t => t.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var number = TableMaker.NextId(this) - 1;
        foreach (var table in from.Tables.ToList())
        {
            HighestTable = ++number;
            if (tables.Contains(table.Name))
            {
                var next = number + 1;
                while (tables.Contains(table.Name + next.ToString(CultureInfo.InvariantCulture)) || from.Tables.Any(t => t.Name.Equals(table.Name + next.ToString(CultureInfo.InvariantCulture), StringComparison.OrdinalIgnoreCase)))
                    next++;
                table.Name += next.ToString(CultureInfo.InvariantCulture);
            }
            tables.Add(table.Name);
            var document = from.Package.ReadXml(table.Part);
            document.Root!.SetAttributeValue("id", number);
            from.Package.Replace(table.Part, PackageParts.Bytes(document));
            HighestTable = number;
        }
        TakeLinks(from, opener);

        var formats = new Dictionary<int, int>();
        var looks = new Dictionary<int, int>();
        var differential = from.StylesPart is { } styles ? from.Package.ReadXml(styles).Root!.Elements().FirstOrDefault(e => e.Name.LocalName == "dxfs")?.Elements().Where(e => e.Name.LocalName == "dxf").ToList() ?? [] : [];
        var parts = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var made = new List<Worksheet>();
        var places = new Dictionary<Worksheet, Worksheet>();
        foreach (var sheet in from.sheets)
        {
            Restyle(sheet, i => formats.TryGetValue(i, out var known) ? known : formats[i] = Styles.Take(from.Styles, i), Look);
            var original = sheet.Part ?? throw new InvalidOperationException($"The sheet {sheet.Name} has no part to copy.");
            var place = SheetParts.Free(Package, SheetParts.Numbered(original).Prefix, ".xml");
            parts[original] = place;
            var type = from.Package.Relationships(from.part).First(r => string.Equals(r.Target, original, StringComparison.OrdinalIgnoreCase)).Type;
            SheetParts.Add(Package, part, place, sheet.HasCells ? SheetWriter.Write(sheet, Strings, this) : from.Package.ReadBytes(original), type, from.Package.ContentType(original));
            foreach (var (was, copy) in SheetParts.TakeRelated(from.Package, original, Package, parts))
                Settle(was, copy);
            var taking = new Worksheet(this, sheet.Name, sheet.Kind, sheet.Visibility, place);
            made.Add(taking);
            places[sheet] = taking;
        }
        TakeCaches(from, parts);
        sheets.InsertRange(index, made);
        foreach (var sheet in made.Where(s => s.HasCells))
        {
            sheet.Load();
            // The entries of the metadata made while it was written are asked for anew when the workbook is saved.
            foreach (var (key, extra) in sheet.Extras.Where(e => Metadata.IsAdded(e.Value.CellMetadata, e.Value.ValueMetadata)).ToList())
                sheet.Extras[key] = extra with { CellMetadata = 0, ValueMetadata = 0 };
            sheet.Touch();
        }
        TakeNames(from, places);
        ExtendedNames.Take(from, this, parts.Values.Where(p => p.StartsWith("/xl/charts/chart", StringComparison.OrdinalIgnoreCase)));
        foreach (var sheet in made.Where(s => s.HasCells))
            ObjectEdits.Renumber(sheet);
        TablesChanged();
        SheetsChanged();
        return made;

        int Look(int index) => looks.TryGetValue(index, out var known) ? known : looks[index] = (uint)index < (uint)differential.Count ? Styles.Take(differential[index]) : -1;

        // The parts beside the sheets name formats and links by number too.
        void Settle(string was, string copy)
        {
            NewTable(copy);
            if (copy.Contains("/tables/", StringComparison.OrdinalIgnoreCase) || copy.Contains("/pivotTables/", StringComparison.OrdinalIgnoreCase))
            {
                var document = Package.ReadXml(copy);
                if (Relook(document.Root!, Look))
                    Package.Replace(copy, PackageParts.Bytes(document));
            }
            else if (copy.Contains("/queryTables/", StringComparison.OrdinalIgnoreCase))
                TakeConnection(from, copy);
            else if (copy.Contains("/drawings/drawing", StringComparison.OrdinalIgnoreCase))
                DropSlicers(copy);
        }
    }

    /// <summary>Gives the cells, rows and columns of a sheet, and what else it says of formats, other numbers.</summary>
    static void Restyle(Worksheet sheet, Func<int, int> format, Func<int, int> look)
    {
        if (!sheet.HasCells)
            return;
        var cells = sheet.Cells;
        for (var r = 0; r < cells.RowCount; r++)
        {
            if (cells.Row(r) == null || cells.Edit(r) is not { } row)
                continue;
            row.Style = format(row.Style);
            for (var i = 0; i < row.Count; i++)
                row.Cells[i].Style = format(row.Cells[i].Style);
        }
        foreach (var section in sheet.Sections.ToList())
        {
            if (section.Markup is not { } markup || section.Name != "cols" && !markup.Contains("dxfId", StringComparison.OrdinalIgnoreCase) && !markup.Contains("slicer", StringComparison.OrdinalIgnoreCase) && !markup.Contains("timeline", StringComparison.OrdinalIgnoreCase)
                || SheetMarkup.Parse(markup) is not { } element)
                continue;
            foreach (var column in element.Elements().Where(e => section.Name == "cols" && e.Attribute("style") != null))
                column.SetAttributeValue("style", int.TryParse((string?)column.Attribute("style"), out var index) ? format(index) : null);
            Relook(element, look);
            // Slicers stay behind: what they show is kept with the workbook they are in.
            foreach (var extension in element.Elements().Where(e => e.Name.LocalName == "ext" && e.Elements().Any(c => c.Name.LocalName is "slicerList" or "timelineRefs")).ToList())
                extension.Remove();
            if (section.Name == "extLst" && !element.HasElements)
                sheet.Sections.Remove(section);
            else
                section.Markup = element.ToString(SaveOptions.DisableFormatting);
        }
    }

    /// <summary>Gives what an element says of differential formats other numbers.</summary>
    static bool Relook(XElement element, Func<int, int> look)
    {
        var any = false;
        foreach (var attribute in element.DescendantsAndSelf().Attributes().Where(a => a.Name.LocalName.EndsWith("dxfId", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            if (!int.TryParse(attribute.Value, NumberStyles.None, CultureInfo.InvariantCulture, out var index))
                continue;
            if (look(index) is >= 0 and var other)
                attribute.Value = other.ToString(CultureInfo.InvariantCulture);
            else
                attribute.Remove();
            any = true;
        }
        return any;
    }

    /// <summary>Adds the other workbooks the sheets of another workbook read to those of this one, whose numbers they get. One that is this workbook is none: formulas name its own sheets then.</summary>
    void TakeLinks(Workbook from, Func<string, Workbook?>? opener)
    {
        if (from.Links.Books.Count == 0)
            return;
        var numbers = new Dictionary<string, string?>(StringComparer.Ordinal);
        for (var i = 0; i < from.Links.Books.Count; i++)
        {
            var link = from.Links.Books[i];
            var path = from.PathOf(link);
            if (link.Kind == LinkSourceKind.Workbook && (FileName is { } own && LinkPath.Same(own, path) || opener?.Invoke(path) == this))
            {
                numbers[Number(i)] = null;
                continue;
            }
            var at = link.Kind == LinkSourceKind.Workbook ? LinkTo(path) : -1;
            if (at < 0)
            {
                Links.Books.Add(link.Kind == LinkSourceKind.Workbook ? link.Moved() : TakeLinkPart(from, link));
                at = Links.Books.Count - 1;
                if (link.Kind == LinkSourceKind.Workbook && LinkPath.IsWhole(path))
                    Lead(Links.Books[at], path);
            }
            else
            {
                foreach (var name in link.Sheets)
                    Links.Books[at].Ask(name);
                Links.Books[at].Changed = Links.Books[at].Touched = true;
            }
            numbers[Number(i)] = Number(at);
        }
        Links.Changed = true;
        Links.Renewed();
        from.Relink(prefix => !numbers.TryGetValue(prefix.Book!, out var number) ? prefix
            : number != null ? LinkRewriter.Prefix(number, prefix.First, prefix.Last)
            : prefix.First == null ? new SheetPrefix("", null, null, null)
            : new SheetPrefix(LinkRewriter.Prefix("0", prefix.First, prefix.Last).Text.Replace("[0]", "", StringComparison.Ordinal), null, prefix.First, prefix.Last));
        foreach (var name in from.Package.PartNames.Where(HasPlaces).ToList())
        {
            var text = System.Text.Encoding.UTF8.GetString(from.Package.ReadBytes(name));
            var other = NumberedPlace().Replace(text, m => numbers.TryGetValue(m.Groups[2].Value, out var number) ? m.Groups[1].Value + (number ?? "0") + "]" : m.Value);
            if (other != text)
                from.Package.Replace(name, System.Text.Encoding.UTF8.GetBytes(other));
        }
    }

    /// <summary>Copies the part of a link to another program, which is kept as the file has it.</summary>
    ExternalBook TakeLinkPart(Workbook from, ExternalBook link)
    {
        if (link.Part is not { } was || from.Package.Relationships(from.part).FirstOrDefault(r => r.Id == link.Id) is not { } relationship)
            return link.Moved();
        var name = SheetParts.Free(Package, PackageParts.Sibling(part, "externalLinks/externalLink"), ".xml");
        var id = SheetParts.Add(Package, part, name, from.Package.ReadBytes(was), relationship.Type, from.Package.ContentType(was));
        if (from.Package.Exists(OpcPackage.RelationshipsPart(was)))
            Package.Replace(OpcPackage.RelationshipsPart(name), from.Package.ReadBytes(OpcPackage.RelationshipsPart(was)));
        return ExternalBook.Read(this, name, id);
    }

    /// <summary>Gives the names of another workbook's sheets to these ones here (see <see cref="TakeSheets"/> for which).</summary>
    void TakeNames(Workbook from, Dictionary<Worksheet, Worksheet> places)
    {
        foreach (var defined in from.Names.Where(n => !ExtendedNames.Is(n.Name)).ToList())
        {
            if (defined.Sheet is { } own)
            {
                if (places.TryGetValue(own, out var here) && Names.Find(defined.Name, here) is not { Sheet: not null })
                    Take(defined, here);
                continue;
            }
            if (Names.Find(defined.Name, null) is not { } there)
            {
                Take(defined, null);
                continue;
            }
            // One that is there for something else: a sheet that is copied alone gets one of its own; several copied together use that of the workbook (both measured).
            if (places.Count == 1 && there.Text != defined.Text && places.Values.First() is var only && Names.Find(defined.Name, only) is not { Sheet: not null })
                Take(defined, only);
        }

        void Take(DefinedName defined, Worksheet? sheet) => Names.Load(new DefinedName(defined.Name, sheet, defined.Text) { Markup = defined.Markup, Hidden = defined.Hidden });
    }

    /// <summary>Enters the pivot caches that came along in the workbook's list, and gives the pivot tables their new numbers.</summary>
    void TakeCaches(Workbook from, Dictionary<string, string> parts)
    {
        foreach (var (was, copy) in parts.Where(p => p.Value.Contains("/pivotCacheDefinition", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            var number = AddPivotCacheEntry(SheetParts.Relate(Package, part, copy, PivotRelationship("pivotCacheDefinition")));
            foreach (var table in parts.Values.Where(p => p.Contains("/pivotTables/", StringComparison.OrdinalIgnoreCase) && Package.Relationships(p).Any(r => string.Equals(r.Target, copy, StringComparison.OrdinalIgnoreCase))).ToList())
            {
                var document = Package.ReadXml(table);
                document.Root!.SetAttributeValue("cacheId", number);
                Package.Replace(table, PackageParts.Bytes(document));
            }
        }
        // Whoever wrote the comments is listed with the workbook.
        if (from.Package.Relationships(from.part).FirstOrDefault(r => r.Is("person") && !r.External && from.Package.Exists(r.Target)) is not { } persons || !parts.Values.Any(p => p.Contains("/threadedComments/", StringComparison.OrdinalIgnoreCase)))
            return;
        if (Package.Relationships(part).FirstOrDefault(r => r.Is("person") && !r.External && Package.Exists(r.Target)) is not { } listed)
        {
            SheetParts.Add(Package, part, "/xl/persons/person.xml", from.Package.ReadBytes(persons.Target), persons.Type, from.Package.ContentType(persons.Target));
            return;
        }
        var list = Package.ReadXml(listed.Target);
        var known = list.Root!.Elements().Select(e => (string?)e.Attribute("id")).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var person in from.Package.ReadXml(persons.Target).Root!.Elements().Where(e => known.Add((string?)e.Attribute("id"))))
            list.Root.Add(new XElement(person));
        Package.Replace(listed.Target, PackageParts.Bytes(list));
    }

    /// <summary>Gives a query's table the connection it had, which gets a number of its own here.</summary>
    void TakeConnection(Workbook from, string table)
    {
        const string Kind = "connections";
        if (from.Package.Relationships(from.part).FirstOrDefault(r => r.Is(Kind) && !r.External && from.Package.Exists(r.Target)) is not { } theirs)
            return;
        var document = Package.ReadXml(table);
        var id = (string?)document.Root!.Attribute("connectionId");
        if (from.Package.ReadXml(theirs.Target).Root!.Elements().FirstOrDefault(e => (string?)e.Attribute("id") == id) is not { } connection)
            return;
        connection = new XElement(connection);
        XDocument list;
        string name;
        if (Package.Relationships(part).FirstOrDefault(r => r.Is(Kind) && !r.External && Package.Exists(r.Target)) is { } mine)
            (list, name) = (Package.ReadXml(mine.Target), mine.Target);
        else
        {
            (list, name) = (new XDocument(new XElement(connection.Name.Namespace + Kind)), PackageParts.Sibling(part, "connections.xml"));
            SheetParts.Add(Package, part, name, PackageParts.Bytes(list), theirs.Type, from.Package.ContentType(theirs.Target));
        }
        var number = list.Root!.Elements().Select(e => int.TryParse((string?)e.Attribute("id"), out var n) ? n : 0).DefaultIfEmpty(0).Max() + 1;
        var names = list.Root.Elements().Select(e => (string?)e.Attribute("name")).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var called = (string?)connection.Attribute("name") ?? "Connection";
        for (var i = 1; !names.Add(called); i++)
            called = (string?)connection.Attribute("name") + i.ToString(CultureInfo.InvariantCulture);
        connection.SetAttributeValue("id", number);
        connection.SetAttributeValue("name", called);
        list.Root.Add(connection);
        Package.Replace(name, PackageParts.Bytes(list));
        document.Root.SetAttributeValue("connectionId", number);
        Package.Replace(table, PackageParts.Bytes(document));
    }

    /// <summary>Takes the frames of slicers out of a drawing whose slicers stayed behind.</summary>
    void DropSlicers(string drawing)
    {
        var document = Package.ReadXml(drawing);
        var frames = document.Root!.Elements().Where(e => e.Descendants().Any(d => d.Name.LocalName == "graphicData" && (string?)d.Attribute("uri") is { } uri && (uri.EndsWith("/slicer", StringComparison.Ordinal) || uri.EndsWith("/timeslicer", StringComparison.Ordinal)))).ToList();
        if (frames.Count == 0)
            return;
        frames.ForEach(f => f.Remove());
        Package.Replace(drawing, PackageParts.Bytes(document));
    }
}
