using System.Collections;
using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx;

/// <summary>
/// A scenario of a sheet (what-if analysis): a set of values for some of its cells under a name, which can be put into
/// the cells to see what the sheet's formulas make of them. The object tells what the sheet says of the scenario now;
/// once the scenario is deleted, asking it throws.
/// </summary>
public sealed class Scenario
{
    readonly Scenarios scenarios;
    string name;

    internal Scenario(Scenarios scenarios, string name) => (this.scenarios, this.name) = (scenarios, name);

    XElement Element => scenarios.Find(name) ?? throw Gone;

    InvalidOperationException Gone => new($"The sheet has no scenario {name}.");

    /// <summary>The name, 1 to 255 characters; a sheet has one scenario of a name, whatever the case of its letters.</summary>
    /// <exception cref="InvalidOperationException">Another scenario of the sheet has the name, or the scenario is locked and the sheet protected.</exception>
    public string Name
    {
        get => name;
        set
        {
            Scenarios.CheckName(value);
            if (!string.Equals(value, name, StringComparison.OrdinalIgnoreCase) && scenarios.Find(value) != null)
                throw new InvalidOperationException($"The sheet has a scenario {value} already.");
            Change(e => e.SetAttributeValue("name", RangeTables.Markup(value)));
            name = value;
        }
    }

    /// <summary>The cells that take the scenario's values. Rows, columns and cells put in, taken out or moved are followed; a cell taken out is one of the scenario no more.</summary>
    public IReadOnlyList<CellRef> Cells => [.. Scenarios.Inputs(Element).Select(i => i.Cell)];

    /// <summary>
    /// The values for the cells, in their order, as they are typed into Excel in the language they were given in
    /// ("0,1", "31.12.2026", "WAHR"): the file keeps them so, and they are read as typed when the scenario is shown.
    /// </summary>
    public IReadOnlyList<string> Values => [.. Scenarios.Inputs(Element).Select(i => i.Text)];

    /// <summary>What is noted about the scenario, up to 255 characters. Excel notes who made it and when.</summary>
    public string Comment
    {
        get => XString.Decode((string?)Element.Attribute("comment") ?? "");
        set
        {
            Scenarios.CheckComment(value);
            Change(e => e.SetAttributeValue("comment", value.Length == 0 ? null : RangeTables.Markup(value)));
        }
    }

    /// <summary>Who made the scenario or changed it last; null where the file does not say.</summary>
    public string? User => (string?)Element.Attribute("user") is { } user ? XString.Decode(user) : null;

    /// <summary>Whether the scenario can be neither changed nor deleted while the sheet is protected (<see cref="SheetAllowances.EditScenarios"/>).</summary>
    public bool Locked
    {
        get => SheetSections.Flag(Element, "locked", false);
        set => Change(e => SheetSections.Flag(e, "locked", value, false));
    }

    /// <summary>Whether Excel leaves the scenario out of its list while the sheet is protected.</summary>
    public bool Hidden
    {
        get => SheetSections.Flag(Element, "hidden", false);
        set => Change(e => SheetSections.Flag(e, "hidden", value, false));
    }

    /// <summary>
    /// Puts the scenario's values into its cells, each read as if it were typed there ("5%" is 0.05 in the format of
    /// percentages, "1.5." a date in a German workbook); a formula in one of the cells gives way to the value. Excel
    /// puts them into locked cells of a protected sheet, too (measured).
    /// </summary>
    public void Show() => scenarios.Show(name);

    /// <summary>
    /// Gives the scenario other cells, other values or both (Excel's ChangeScenario). A cell without a value given
    /// keeps the one the scenario has for it, a new cell takes what it holds.
    /// </summary>
    /// <param name="cells">The cells, up to 32 of the scenario's sheet.</param>
    /// <param name="values">Their values, row by row (<see cref="Scenarios.Add(IReadOnlyList{RangeRef}, string, IReadOnlyList{CellValue}?, string?, bool?, bool, string?)"/>).</param>
    /// <param name="user">Who changes it: Excel notes the name and the day below the comment.</param>
    public void Change(IReadOnlyList<RangeRef> cells, IReadOnlyList<CellValue>? values = null, string? user = null)
    {
        var places = Scenarios.Places(cells);
        Change(e => scenarios.Put(e, places, values, user));
    }

    /// <inheritdoc cref="Change(IReadOnlyList{RangeRef}, IReadOnlyList{CellValue}?, string?)"/>
    public void Change(string cells, IReadOnlyList<CellValue>? values = null, string? user = null) => Change(Worksheet.Ranges(cells), values, user);

    /// <summary>Takes the scenario away; the cells keep what they hold.</summary>
    public void Delete() => scenarios.Delete(name);

    void Change(Action<XElement> change) => scenarios.Change(name, change);
}

/// <summary>
/// The scenarios of a sheet in the order they were made (Excel's scenario manager; measured: scratch files of Excel 16
/// and tests/corpus/xlsx/questions/make/30-scenarios).
/// </summary>
public sealed partial class Scenarios : IReadOnlyList<Scenario>
{
    readonly Worksheet sheet;

    internal Scenarios(Worksheet sheet) => this.sheet = sheet;

    const string Section = "scenarios", Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    /// <summary>The most cells a scenario changes.</summary>
    const int MaxCells = 32;

    /// <summary>The elements of the scenarios as they are; those without a name or without any cell left are none (Excel does not keep them).</summary>
    IEnumerable<XElement> Elements() =>
        SheetSections.Find(sheet, Section)?.Elements().Where(e => e.Name.LocalName == "scenario" && (string?)e.Attribute("name") is { Length: > 0 } && Inputs(e).Count > 0) ?? [];

    static string NameOf(XElement element) => XString.Decode((string?)element.Attribute("name") ?? "");

    internal XElement? Find(string name) => Elements().FirstOrDefault(e => Same(NameOf(e), name));

    static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

    public int Count => Elements().Count();

    public Scenario this[int index]
    {
        get
        {
            ArgumentOutOfRangeException.ThrowIfNegative(index);
            return Elements().ElementAtOrDefault(index) is { } element ? new Scenario(this, NameOf(element)) : throw new ArgumentOutOfRangeException(nameof(index), index, "The sheet has no such scenario.");
        }
    }

    /// <summary>The scenario of a name, whatever the case of its letters; null where the sheet has none.</summary>
    public Scenario? this[string name] => Find(name) is { } element ? new Scenario(this, NameOf(element)) : null;

    public IEnumerator<Scenario> GetEnumerator() => Elements().Select(e => new Scenario(this, NameOf(e))).ToList().GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    // ---------------------------------------------------------------- what the markup says

    /// <summary>A changing cell with its value as typed, and the number format the cell had where the value is the cell's.</summary>
    internal readonly record struct Input(CellRef Cell, string Text, int? Format);

    /// <summary>The changing cells of a scenario; one marked as deleted is none any more.</summary>
    internal static List<Input> Inputs(XElement scenario)
    {
        var inputs = new List<Input>();
        foreach (var input in scenario.Elements().Where(e => e.Name.LocalName == "inputCells"))
        {
            if (!SheetSections.Flag(input, "deleted", false) && CellRef.TryParse((string?)input.Attribute("r"), out var cell))
                inputs.Add(new Input(cell, XString.Decode((string?)input.Attribute("val") ?? ""), (int?)SheetSections.Number(input, "numFmtId")));
        }
        return inputs;
    }

    static void Write(XElement scenario, List<Input> inputs)
    {
        scenario.Elements().Where(e => e.Name.LocalName == "inputCells").Remove();
        scenario.SetAttributeValue("count", inputs.Count);
        foreach (var (cell, text, format) in inputs)
            scenario.Add(new XElement(scenario.Name.Namespace + "inputCells", new XAttribute("r", cell.ToString()), new XAttribute("val", RangeTables.Markup(text)), format is { } id ? new XAttribute("numFmtId", id) : null));
    }

    // ---------------------------------------------------------------- what is given

    internal static void CheckName(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        if (name.Length is 0 or > 255)
            throw new ArgumentException("The name of a scenario has 1 to 255 characters.", nameof(name));
    }

    internal static void CheckComment(string comment)
    {
        ArgumentNullException.ThrowIfNull(comment);
        if (comment.Length > 255)
            throw new ArgumentException("The comment of a scenario has no more than 255 characters.", nameof(comment));
    }

    /// <summary>The cells of ranges, row by row, each once (measured: B1 given twice is one cell).</summary>
    internal static List<CellRef> Places(IReadOnlyList<RangeRef> ranges)
    {
        ArgumentNullException.ThrowIfNull(ranges);
        var cells = new List<CellRef>();
        if (ranges.Sum(r => r.Count) is 0 or > 1024)
            throw new InvalidOperationException($"A scenario has 1 to {MaxCells} changing cells.");
        foreach (var range in ranges)
        {
            for (var r = range.Row; r <= range.LastRow; r++)
            {
                for (var c = range.Column; c <= range.LastColumn; c++)
                {
                    if (!cells.Contains(new CellRef(r, c)))
                        cells.Add(new CellRef(r, c));
                }
            }
        }
        return cells.Count <= MaxCells && cells.All(c => c.IsValid) ? cells : throw new InvalidOperationException($"A scenario has 1 to {MaxCells} changing cells.");
    }

    /// <summary>
    /// Gives a scenario its cells with their values: those given, else the ones it had for them, else what the cells
    /// hold now, as the culture writes it without the cell's format, whose number is kept beside it (measured: "0,1" and 9 for a cell that shows 10%).
    /// </summary>
    internal void Put(XElement scenario, List<CellRef> cells, IReadOnlyList<CellValue>? values, string? user)
    {
        var had = Inputs(scenario);
        var made = new List<Input>();
        for (var i = 0; i < cells.Count; i++)
        {
            var cell = cells[i];
            if (i < (values?.Count ?? 0))
                made.Add(new Input(cell, Typed(values![i]), null));
            else if (had.FindIndex(h => h.Cell == cell) is >= 0 and var at)
                made.Add(had[at]);
            else
                made.Add(new Input(cell, Typed(sheet[cell.Row, cell.Column]), sheet.Style(cell.Row, cell.Column).NumberFormatId is > 0 and var id ? id : null));
        }
        Write(scenario, made);
        if (user == null)
            return;
        // Below what is noted Excel writes who changed the scenario last and when, one such line for a day (measured).
        scenario.SetAttributeValue("user", RangeTables.Markup(user));
        if (had.Count == 0)
            return;
        var note = XString.Decode((string?)scenario.Attribute("comment") ?? "");
        var line = Note(sheet.Workbook.Culture.Language.Scenarios.Changed, user);
        if (!note.EndsWith(line, StringComparison.Ordinal) && note.Length + 1 + line.Length <= 255)
            scenario.SetAttributeValue("comment", RangeTables.Markup(note.Length == 0 ? line : note + "\n" + line));
    }

    /// <summary>"Created by Ann on 1/31/2026": the day in the culture's short form.</summary>
    string Note(string words, string user) => string.Format(CultureInfo.InvariantCulture, words, user, Today);

    string Today
    {
        get
        {
            var (book, now) = (sheet.Workbook, sheet.Workbook.Clock?.Invoke() ?? DateTime.Now);
            return NumberFormat.BuiltIn(14, book.Culture).Format(CellValue.From(DateSerial.FromDateTime(now.Date, book.Date1904)), book.Culture, book.Date1904).Text;
        }
    }

    /// <summary>
    /// A value as it is typed: a number in 15 digits with the culture's separators, the culture's logical and error
    /// values, a text as it is. A formula is no value (Excel refuses it).
    /// </summary>
    string Typed(CellValue value) => Typed(value, sheet.Workbook.Culture);

    static string Typed(CellValue value, Culture culture)
    {
        return value.Kind switch
        {
            ValueKind.Empty => "",
            ValueKind.Number => culture.General(value.Number),
            ValueKind.Logical => culture.Logical(value.Logical),
            ValueKind.Error => culture.Language.ErrorText(value.Error),
            _ when value.Text.StartsWith('=') => throw new InvalidOperationException("The value of a scenario cannot be a formula."),
            _ => value.Text,
        };
    }

    /// <summary>What the cells of a scenario come to hold where it is shown, in their order.</summary>
    internal IReadOnlyList<CellValue> Held(string name) => Find(name) is { } element ? [.. Inputs(element).Select(i => sheet.Taken(i.Cell.Row, i.Cell.Column, i.Text))] : [];

    /// <summary>
    /// Says the values that were typed for the language the workbook had in the one it has now: where a file held numbers and the scenarios' texts were made of them,
    /// a text that says a number, a logical value or an error the way the other language does means just that.
    /// </summary>
    internal void Retype(Culture from)
    {
        if (Count == 0)
            return;
        SheetSections.Change(sheet, Section, all =>
        {
            foreach (var input in all.Descendants().Where(e => e.Name.LocalName == "inputCells"))
            {
                var text = XString.Decode((string?)input.Attribute("val") ?? "");
                if (text.Length > 0 && from.ReadEntry(text, sheet.Workbook.Date1904, 2000, false, out _) is { Kind: ValueKind.Number or ValueKind.Logical or ValueKind.Error } value && Typed(value, from) == text)
                    input.SetAttributeValue("val", RangeTables.Markup(Typed(value)));
            }
        });
    }

    // ---------------------------------------------------------------- changes

    /// <summary>A locked scenario of a protected sheet cannot be changed unless the protection leaves scenarios to the user.</summary>
    void CheckLocked(XElement scenario)
    {
        if (Protected && SheetSections.Flag(scenario, "locked", false))
            throw new InvalidOperationException("The scenario is locked and the sheet protected.");
    }

    /// <summary>Whether the sheet's protection reaches its scenarios.</summary>
    bool Protected => Refusals.Protection(sheet) is { } protection && SheetSections.Flag(protection, Section, false);

    internal void Change(string name, Action<XElement> change)
    {
        // In a shared workbook scenarios are shown and reported on, and that is all (measured).
        Refusals.Unshared(sheet.Workbook);
        CheckLocked(Find(name) ?? throw new InvalidOperationException($"The sheet has no scenario {name}."));
        SheetSections.Change(sheet, Section, all => change(all.Elements().First(e => e.Name.LocalName == "scenario" && Same(NameOf(e), name))));
        sheet.Workbook.Touched();
    }

    /// <summary>
    /// Makes a scenario (Excel's Scenarios.Add). Values are given row by row for the cells; a text is read as typed when
    /// the scenario is shown ("5%", "31.12.2026"), and a cell without a value takes what it holds now.
    /// </summary>
    /// <param name="cells">The cells that take the values, up to 32 of this sheet.</param>
    /// <param name="name">1 to 255 characters; one that no other scenario of the sheet has.</param>
    /// <param name="comment">A note, up to 255 characters; without one Excel notes who made the scenario and when, where the user is known.</param>
    /// <param name="locked">Whether it can be neither changed nor deleted while the sheet is protected; by default it is, unless the sheet is protected now (as in Excel).</param>
    /// <param name="hidden">Whether Excel leaves it out of its list while the sheet is protected.</param>
    /// <param name="user">Who makes it.</param>
    /// <exception cref="InvalidOperationException">The sheet has a scenario of the name, the cells are more than 32, or a value is a formula.</exception>
    public Scenario Add(string name, IReadOnlyList<RangeRef> cells, IReadOnlyList<CellValue>? values = null, string? comment = null, bool? locked = null, bool hidden = false, string? user = null)
    {
        CheckName(name);
        if (comment != null)
            CheckComment(comment);
        Refusals.Unshared(sheet.Workbook);
        RangeEditor.Ready(sheet);
        if (Find(name) != null)
            throw new InvalidOperationException($"The sheet has a scenario {name} already.");
        var places = Places(cells);
        var element = new XElement(XName.Get("scenario", Main), new XAttribute("name", RangeTables.Markup(name)));
        SheetSections.Flag(element, "locked", locked ?? !Protected, false);
        SheetSections.Flag(element, "hidden", hidden, false);
        element.SetAttributeValue("count", 0);
        Put(element, places, values, user);
        if ((comment ?? (user != null ? Note(sheet.Workbook.Culture.Language.Scenarios.Made, user) : "")) is { Length: > 0 } note)
            element.SetAttributeValue("comment", RangeTables.Markup(note));
        SheetSections.Change(sheet, Section, all =>
        {
            if (all.Attribute("current") == null)
                all.SetAttributeValue("current", 0);
            Take(all, element);
        });
        sheet.Workbook.Touched();
        return new Scenario(this, name);
    }

    /// <inheritdoc cref="Add(string, IReadOnlyList{RangeRef}, IReadOnlyList{CellValue}?, string?, bool?, bool, string?)"/>
    public Scenario Add(string name, string cells, IReadOnlyList<CellValue>? values = null, string? comment = null, bool? locked = null, bool hidden = false, string? user = null) =>
        Add(name, Worksheet.Ranges(cells), values, comment, locked, hidden, user);

    /// <summary>Puts a scenario behind the others, in the names of their markup.</summary>
    static void Take(XElement all, XElement scenario)
    {
        foreach (var element in scenario.DescendantsAndSelf())
            element.Name = all.Name.Namespace + element.Name.LocalName;
        all.Add(scenario);
    }

    internal void Delete(string name)
    {
        Refusals.Unshared(sheet.Workbook);
        CheckLocked(Find(name) ?? throw new InvalidOperationException($"The sheet has no scenario {name}."));
        SheetSections.Change(sheet, Section, all => Remove(all, all.Elements().First(e => e.Name.LocalName == "scenario" && Same(NameOf(e), name))));
        sheet.Workbook.Touched();
    }

    /// <summary>
    /// Takes a scenario out of the list. The one selected in Excel's list is then the one before it; the one shown last
    /// is forgotten with it (measured).
    /// </summary>
    static void Remove(XElement all, XElement scenario)
    {
        var index = all.Elements().Where(e => e.Name.LocalName == "scenario").TakeWhile(e => e != scenario).Count();
        scenario.Remove();
        if (!all.HasElements)
        {
            all.RemoveAttributes();
            return;
        }
        all.SetAttributeValue("current", Math.Max(0, index - 1));
        if (SheetSections.Number(all, "show") is { } shown && shown >= index)
            all.SetAttributeValue("show", shown == index ? null : (int)shown - 1);
    }

    internal void Show(string name)
    {
        var scenario = Find(name) ?? throw new InvalidOperationException($"The sheet has no scenario {name}.");
        RangeEditor.Ready(sheet);
        foreach (var (cell, text, _) in Inputs(scenario))
        {
            sheet.Take(cell.Row, cell.Column, text);
        }
        SheetSections.Change(sheet, Section, all =>
        {
            var index = all.Elements().Where(e => e.Name.LocalName == "scenario").TakeWhile(e => !Same(NameOf(e), name)).Count();
            all.SetAttributeValue("current", index);
            all.SetAttributeValue("show", index);
        });
        sheet.Workbook.Touched();
    }

    /// <summary>
    /// Takes over the scenarios of another sheet, for the cells at the same places of this one (Excel's Scenarios.Merge).
    /// One whose name this sheet has already gets the day behind its name, and a number where that is taken, too
    /// (measured: "Best 12/23/2026", then "Best 12/23/2026 1").
    /// </summary>
    /// <exception cref="InvalidOperationException">The other sheet has no scenarios, or it is this one.</exception>
    public void Merge(Worksheet source)
    {
        ArgumentNullException.ThrowIfNull(source);
        if (ReferenceEquals(source, sheet))
            throw new InvalidOperationException("The scenarios are to come from another sheet.");
        Refusals.Unshared(sheet.Workbook);
        RangeEditor.Ready(sheet);
        var others = source.Scenarios.Elements().ToList();
        if (others.Count == 0)
            throw new InvalidOperationException($"{source.Name} has no scenarios.");
        var names = Elements().Select(NameOf).ToHashSet(StringComparer.OrdinalIgnoreCase);
        SheetSections.Change(sheet, Section, all =>
        {
            if (all.Attribute("current") == null)
                all.SetAttributeValue("current", 0);
            foreach (var other in others)
            {
                var name = NameOf(other);
                if (names.Contains(name))
                {
                    var dated = $"{name} {Today}";
                    name = dated;
                    for (var n = 1; names.Contains(name); n++)
                        name = $"{dated} {n.ToString(CultureInfo.InvariantCulture)}";
                }
                names.Add(name);
                other.SetAttributeValue("name", RangeTables.Markup(name));
                Take(all, other);
            }
        });
        sheet.Workbook.Touched();
    }

    /// <summary>
    /// The scenarios after an edit that moves cells: a changing cell goes where its cell goes; one that is gone, or that
    /// went to another sheet, is none of the scenario's any more, and a scenario without any is no more (measured). The cells whose results a summary was made of last follow, too.
    /// </summary>
    internal static List<XElement>? Moved(XElement all, Worksheet sheet, CellEdit edit)
    {
        var changed = false;
        foreach (var scenario in all.Elements().Where(e => e.Name.LocalName == "scenario").ToList())
        {
            var any = false;
            foreach (var input in scenario.Elements().Where(e => e.Name.LocalName == "inputCells").ToList())
            {
                if (!CellRef.TryParse((string?)input.Attribute("r"), out var cell))
                    continue;
                var (named, range) = (sheet, new RangeRef(cell));
                var fate = edit.Map(ref named, ref range, true);
                if (fate == Fate.Kept)
                    continue;
                any = true;
                if (fate == Fate.Lost || !ReferenceEquals(named, sheet))
                    input.Remove();
                else
                    input.SetAttributeValue("r", range.First.ToString());
            }
            if (!any)
                continue;
            changed = true;
            var left = scenario.Elements().Count(e => e.Name.LocalName == "inputCells");
            if (left > 0)
                scenario.SetAttributeValue("count", left);
            else
                Remove(all, scenario);
        }
        return !changed ? null : all.HasElements ? [all] : [];
    }
}

public sealed partial class Worksheet
{
    /// <summary>The sheet's scenarios: sets of values for its cells, each under a name (what-if analysis).</summary>
    public Scenarios Scenarios => new(this);
}
