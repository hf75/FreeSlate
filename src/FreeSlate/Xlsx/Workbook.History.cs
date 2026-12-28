using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Model;

namespace FreeSlate;

// What the workbook holds at a moment beside the rows of its sheets, to be kept and put back (see History).
public sealed partial class Workbook
{
    History? history;

    /// <summary>Keeps what the workbook held before it is changed, once somebody wants to know.</summary>
    internal Journal? Journal { get; private set; }

    /// <summary>What the user did step by step, to be undone and done again.</summary>
    public History History => history ??= new History(this);

    /// <summary>The journal of what changes, begun where there is none.</summary>
    internal Journal Keep()
    {
        if (Journal != null)
            return Journal;
        Journal = new Journal();
        foreach (var sheet in sheets.Where(s => s.IsLoaded))
            sheet.Cells.Journal = Journal;
        Styles.Journal = Journal;
        markup.Changed += (_, _) => kept = null;
        return Journal;
    }

    /// <summary>A sheet was read from its part.</summary>
    internal void Loaded(Worksheet sheet)
    {
        sheet.Cells.Journal = Journal;
        history?.Loaded(sheet);
    }

    /// <summary>The workbook part's markup as it was kept last, as long as it says the same: whole, and without what the window shows.</summary>
    (XElement Root, XElement Quiet)? kept;

    internal readonly record struct SheetLook(Worksheet Sheet, string Name, SheetVisibility Visibility);

    /// <summary>What the workbook holds at a moment beside the rows of its sheets. What is as it was in the state before is shared with that.</summary>
    internal sealed class State
    {
        public required PackageChanges Package { get; init; }
        public required XElement Root { get; init; }
        public required XElement Rest { get; init; }
        public required DefinedNames.Kept[] Names { get; init; }
        public required SheetLook[] Sheets { get; init; }
        public required Worksheet Front { get; init; }
        public Dictionary<Worksheet, XElement>? Entries { get; init; }
        public Worksheet? Active { get; init; }
        public (bool Names, bool Sheets, bool Part, bool Formulas) Flags { get; init; }

        /// <summary>Which windows there were: another number stands for others.</summary>
        public int Windows { get; init; }

        public required FreeSlate.Xlsx.Sharing.SharedState Shared { get; init; }
        public required MacroState Macros { get; init; }
        public required ModelState Model { get; init; }

        /// <summary>What is known of the links to other workbooks beside what their parts say.</summary>
        public Dictionary<string, ExternalBook.Story>? Links { get; init; }

        /// <summary>What the sheets read so far hold beside their rows; a sheet read later is added then.</summary>
        public Dictionary<Worksheet, SheetContent> Contents { get; } = [];

        public void Add(Worksheet sheet) => Contents.TryAdd(sheet, SheetContent.Take(sheet, null));

        /// <summary>Whether the state is another one in nothing but what the window shows and what the calculation did.</summary>
        public bool Holds(State other)
        {
            if (!Package.Same(other.Package) || !ReferenceEquals(Rest, other.Rest) || !ReferenceEquals(Names, other.Names) || !ReferenceEquals(Sheets, other.Sheets)
                || Shared != other.Shared || !Macros.Same(other.Macros) || !Model.Same(other.Model))
                return false;
            foreach (var (sheet, content) in Contents)
            {
                if (other.Contents.TryGetValue(sheet, out var had) && !content.Holds(had))
                    return false;
            }
            return true;
        }
    }

    /// <summary>What a sheet holds beside its rows.</summary>
    internal sealed class SheetContent
    {
        public required (string Name, string? Markup)[] Sections { get; init; }

        /// <summary>The start of the sheet's root, which declares the names its sections use.</summary>
        public required string Root { get; init; }

        public required IReadOnlyDictionary<long, CellExtra> Extras { get; init; }
        public required IReadOnlyDictionary<long, ArrayFormula> Arrays { get; init; }
        public required IReadOnlyDictionary<long, DataTable> DataTables { get; init; }
        public bool HidesNew { get; init; }
        public bool Changed { get; init; }

        /// <summary>The named view the sheet is shown in.</summary>
        public Xlsx.Sorting.EnteredView? Entered { get; init; }

        /// <summary>Which rows and columns of its file the sheet's are.</summary>
        public Xlsx.Ods.OdsOrigin? Origin { get; init; }

        const string Views = "sheetViews";

        public static SheetContent Take(Worksheet sheet, SheetContent? before)
        {
            var sections = sheet.Sections;
            var same = before != null && before.Sections.Length == sections.Count;
            for (var i = 0; same && i < sections.Count; i++)
                same = before!.Sections[i] == (sections[i].Name, sections[i].Markup);
            var (extras, arrays, tables) = (sheet.Extras.Copy(), sheet.Arrays.Copy(), sheet.DataTables.Copy());
            if (same && ReferenceEquals(extras, before!.Extras) && ReferenceEquals(arrays, before.Arrays) && ReferenceEquals(tables, before.DataTables)
                && before.HidesNew == sheet.Cells.HidesNew && before.Changed == sheet.Changed && before.Root == sheet.RootStart && ReferenceEquals(before.Entered, sheet.EnteredView) && ReferenceEquals(before.Origin, sheet.Origin))
                return before;
            return new SheetContent
            {
                Sections = same ? before!.Sections : sections.Select(s => (s.Name, s.Markup)).ToArray(), Extras = extras, Arrays = arrays, DataTables = tables, HidesNew = sheet.Cells.HidesNew,
                Changed = sheet.Changed, Root = sheet.RootStart, Entered = sheet.EnteredView, Origin = sheet.Origin,
            };
        }

        public bool Holds(SheetContent other)
        {
            if (ReferenceEquals(this, other))
                return true;
            if (HidesNew != other.HidesNew || !ReferenceEquals(Extras, other.Extras) || !ReferenceEquals(DataTables, other.DataTables) || !ReferenceEquals(Entered, other.Entered))
                return false;
            if (!ReferenceEquals(Arrays, other.Arrays))
            {
                // The range of a dynamic array follows from its result.
                if (Arrays.Count != other.Arrays.Count)
                    return false;
                foreach (var (key, array) in Arrays)
                {
                    if (!other.Arrays.TryGetValue(key, out var had) || array != had && !(array.Dynamic && array == had with { Range = array.Range }))
                        return false;
                }
            }
            return ReferenceEquals(Sections, other.Sections) || Sections.Where(s => s.Name != Views).SequenceEqual(other.Sections.Where(s => s.Name != Views));
        }

        /// <summary>Gives the sheet what was kept, its window's view from another state where one is given. Whether it held something else.</summary>
        public bool Restore(Worksheet sheet, SheetContent? views)
        {
            var wanted = Sections;
            if (views != null && Array.Find(views.Sections, s => s.Name == Views) is { Markup: not null } view)
                wanted = Sections.Select(s => s.Name == Views ? view : s).ToArray();
            var changed = false;
            if (!sheet.Sections.Select(s => (s.Name, s.Markup)).SequenceEqual(wanted))
            {
                sheet.Sections.Clear();
                sheet.Sections.AddRange(wanted.Select(s => new SheetSection(s.Name, s.Markup)));
                changed = true;
            }
            changed |= !ReferenceEquals(sheet.Extras.Copy(), Extras) || !ReferenceEquals(sheet.Arrays.Copy(), Arrays) || !ReferenceEquals(sheet.DataTables.Copy(), DataTables);
            changed |= !ReferenceEquals(sheet.EnteredView, Entered);
            sheet.EnteredView = Entered;
            sheet.Origin = Origin;
            sheet.Extras.Restore(Extras);
            sheet.Arrays.Restore(Arrays);
            sheet.DataTables.Restore(DataTables);
            sheet.Cells.HidesNew = HidesNew;
            sheet.Changed = Changed;
            sheet.RootStart = Root;
            return changed;
        }
    }

    /// <summary>What the workbook holds now beside the rows of its sheets; what did not change since a state before is shared with it.</summary>
    internal State Take(State? before)
    {
        Keep();
        Settle();
        var data = TakeModel(before?.Model);
        WriteLinks();
        if (kept == null)
        {
            var root = new XElement(markup.Root!);
            var rest = new XElement(root);
            // Names and sheets are compared as such; their markup is only written when the workbook is saved.
            rest.Elements().Where(e => e.Name.LocalName is "bookViews" or "definedNames" or "sheets").Remove();
            kept = (root, before != null && XNode.DeepEquals(rest, before.Rest) ? before.Rest : rest);
        }
        else if (before != null && !ReferenceEquals(kept.Value.Quiet, before.Rest) && XNode.DeepEquals(kept.Value.Quiet, before.Rest))
            kept = (kept.Value.Root, before.Rest);
        var names = Names.Take();
        var looks = sheets.Select(s => new SheetLook(s, s.Name, s.Visibility)).ToArray();
        var state = new State
        {
            Package = Package.Changes, Root = kept.Value.Root, Rest = kept.Value.Quiet,
            Names = before != null && names.AsSpan().SequenceEqual(before.Names) ? before.Names : names,
            Sheets = before != null && looks.AsSpan().SequenceEqual(before.Sheets) ? before.Sheets : looks,
            Front = FirstFront, Entries = sheetEntries?.ToDictionary(e => e.Key, e => new XElement(e.Value)), Active = activeSheet,
            Flags = (namesChanged, sheetsChanged, partChanged, FormulasChanged), Shared = shared, Macros = TakeMacros(before?.Macros), Model = data,
            Links = links == null ? linkStories : links.Tell(), Windows = windowsVersion,
        };
        foreach (var sheet in sheets.Where(s => s.IsLoaded))
            state.Contents[sheet] = SheetContent.Take(sheet, before?.Contents.GetValueOrDefault(sheet));
        return state;
    }

    /// <summary>
    /// Does something that changes the workbook only to see what comes of it, and puts back what the workbook held
    /// before: nothing of it is left to be undone, and the step under way goes on.
    /// </summary>
    internal void Attempt(Action change)
    {
        var journal = Keep();
        var (step, edited) = (journal.Step, journal.Edited);
        var before = Take(null);
        var changes = new List<Change>();
        journal.Step = changes;
        journal.Next();
        try
        {
            change();
        }
        finally
        {
            journal.Step = null;
            journal.Revert(changes);
            Restore(before);
            (journal.Step, journal.Edited) = (step, edited);
            journal.Next();
        }
    }

    /// <summary>
    /// Gives the workbook what it held at a moment, beside the rows of its sheets, which their journal brings back.
    /// Where a state is given for it, the window shows what it showed then.
    /// </summary>
    internal void Restore(State state, State? window = null)
    {
        var other = false;
        var windows = KeepWindows(state, window);
        linkStories = state.Links;
        customXml?.Forget();
        var parts = Package.Restore(state.Package);
        if (parts.Count > 0)
        {
            Parts.Renewed();
            // Pivot tables and caches are read anew where any of their parts is another now.
            if (parts.Any(p => p.Contains("pivot", StringComparison.OrdinalIgnoreCase)))
            {
                pivotCaches.Clear();
                pivotTables.Clear();
                other = true;
            }
            if (parts.Any(p => p.Contains("table", StringComparison.OrdinalIgnoreCase) || Package.ContentType(p).Contains("table+xml", StringComparison.OrdinalIgnoreCase)))
                ForgetTables();
            if (parts.Any(p => p.Contains("externalLink", StringComparison.OrdinalIgnoreCase)))
            {
                links = null;
                other = true;
            }
        }
        if (kept is not { } now || !ReferenceEquals(now.Root, state.Root))
        {
            other |= kept?.Quiet is not { } rest || !ReferenceEquals(rest, state.Rest) && !XNode.DeepEquals(rest, state.Rest);
            markup.Root!.ReplaceWith(new XElement(state.Root));
            links = null;
            date1904 = Setting("date1904", false);
            displayed = CalculationSetting("fullPrecision") is "0" or "false";
            kept = (state.Root, state.Rest);
        }
        // The windows themselves are nothing one undoes, as in Excel.
        var others = PutWindows(windows.Views);
        other |= Names.Restore(state.Names);
        if (!sheets.Select(s => new SheetLook(s, s.Name, s.Visibility)).SequenceEqual(state.Sheets))
        {
            sheets.Clear();
            foreach (var (sheet, name, visibility) in state.Sheets)
            {
                sheet.Name = name;
                sheet.Shown(visibility);
                sheets.Add(sheet);
            }
            SheetsVersion++;
            ForgetTables();
            other = true;
        }
        (sheetEntries, activeSheet) = (state.Entries?.ToDictionary(e => e.Key, e => new XElement(e.Value)), state.Active);
        foreach (var (sheet, content) in state.Contents)
        {
            var lotus = sheet.LotusEvaluation;
            if (content.Restore(sheet, windows.Shown?.GetValueOrDefault(sheet) ?? window?.Contents.GetValueOrDefault(sheet)))
                other |= content.DataTables.Count > 0;
            if (windows.Shown?.ContainsKey(sheet) == false)
                sheet.FitViews(Windows.Count);
            sheet.MarkupChanged();
            other |= sheet.LotusEvaluation != lotus;
            sheet.ValuesChanged();
        }
        (namesChanged, sheetsChanged, partChanged, FormulasChanged) = state.Flags;
        partChanged |= others;
        PutFronts(windows.Fronts);
        shared = state.Shared;
        RestoreMacros(state.Macros, parts.Any(p => string.Equals(p, MacrosPart, StringComparison.OrdinalIgnoreCase)));
        RestoreModel(state.Model, parts.Any(p => string.Equals(p, ModelParts.PartOf(Package, part), StringComparison.OrdinalIgnoreCase)));
        if (window != null && FirstFront != window.Front && sheets.Contains(window.Front) && window.Front.Visibility == SheetVisibility.Visible)
            ToFirst(window.Front);
        Revision++;
        if (other)
            Edited();
        else
            Touched();
    }
}
