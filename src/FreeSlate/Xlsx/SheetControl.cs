using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

/// <summary>What a form control is.</summary>
public enum ControlKind
{
    /// <summary>A button that calls a macro.</summary>
    Button,
    CheckBox,
    /// <summary>One of several buttons of which one is on.</summary>
    OptionButton,
    /// <summary>A frame with a title; the option buttons in it are a group of their own.</summary>
    GroupBox,
    Label,
    ListBox,
    /// <summary>A field that shows the chosen entry of a list, which drops down from it.</summary>
    DropDown,
    ScrollBar,
    /// <summary>Two arrows that raise and lower a number.</summary>
    Spinner,
    /// <summary>A field for a text, which only dialog sheets have.</summary>
    EditBox,
    /// <summary>The frame of a dialog sheet.</summary>
    Dialog,
}

/// <summary>What a check box or an option button shows.</summary>
public enum ControlState
{
    Off,
    On,
    /// <summary>Neither: a check box filled in gray, whose cell says #N/A.</summary>
    Mixed,
}

/// <summary>How many entries of a list box can be chosen.</summary>
public enum ListSelection
{
    Single,
    /// <summary>Several: a click takes an entry in or out.</summary>
    Multiple,
    /// <summary>Several, taken in with Ctrl and Shift; a click alone chooses one.</summary>
    Extended,
}

/// <summary>
/// A form control on a sheet: a button, a check box, a list and so on, as Excel's Developer tab puts them there. A control
/// may be linked to a cell: what a user does to the control is written into the cell, and what the cell holds is what
/// the control shows. A change here is one a user makes with the control: calculate afterwards as after any change
/// (<see cref="Workbook.Recalculate"/>). A program with a window finds the control under the mouse and its parts by SheetWindow.
/// </summary>
public sealed partial class SheetControl
{
    /// <summary>The least and the greatest number a scroll bar or spinner takes for its limits and steps.</summary>
    const int Most = 30000;

    readonly int id;

    internal SheetControl(Worksheet sheet, int id) => (Sheet, this.id) = (sheet, id);

    public Worksheet Sheet { get; }

    internal KeptObject Kept => Sheet.Objects.Find(id) ?? throw new InvalidOperationException("The control was deleted.");

    /// <summary>The number the control has among the objects of the workbook's old drawings: in the order they were made.</summary>
    internal int Id => id;

    /// <summary>The control as an object on the sheet: its place, its name, whether it prints, the macro it calls.</summary>
    public SheetDrawing Drawing => SheetDrawing.Of(Sheet, Kept);

    public ControlKind Kind => Kept.ControlKind!.Value;

    /// <summary>The control's name, as Excel's name box shows it.</summary>
    public string Name { get => Drawing.Name; set => Drawing.Name = value; }

    /// <summary>Whether the control takes clicks. Excel shows one that does not like any other.</summary>
    public bool Enabled
    {
        get => Kept.Enabled;
        set => Change(kept => kept.Set("disabled", value ? null : "1", "Disabled", value ? null : ""));
    }

    /// <summary>Whether the control has edges as of a sunken or raised plate; a new one is flat but for buttons.</summary>
    public bool ThreeD
    {
        get => !Flag("noThreeD") && !(Kind is ControlKind.ListBox or ControlKind.DropDown && Flag("noThreeD2"));
        set => Change(_ => Put("noThreeD", value ? null : "1"));
    }

    /// <summary>Changes the control itself, which a protected sheet refuses.</summary>
    void Change(Action<KeptObject> change)
    {
        Sheet.Drawable();
        Settle(change);
    }

    /// <summary>Changes what the control shows, which is a user's to do also on a protected sheet.</summary>
    void Settle(Action<KeptObject> change)
    {
        Sheet.Reached();
        var kept = Kept;
        change(kept);
        kept.Write();
    }

    string? Get(string name) => ControlProperties.Get(Kept, Kind, name);

    int Number(string name, int usual) => ControlProperties.Number(Kept, Kind, name, usual);

    bool Flag(string name) => ControlProperties.Flag(Kept, Kind, name);

    void Put(string name, string? value) => ControlProperties.Set(Kept, Kind, name, value);

    static string Int(int value) => value.ToString(CultureInfo.InvariantCulture);

    void Only(string what, params ReadOnlySpan<ControlKind> kinds)
    {
        if (!kinds.Contains(Kind))
            throw new InvalidOperationException($"A {Kind} has no {what}.");
    }

    // ---------------------------------------------------------------- text

    static bool HasText(ControlKind kind) => ObjectNames.HasText(kind);

    /// <summary>The control's text, its lines apart by line breaks; empty for a kind without one. A new text takes the font the first letter had.</summary>
    public string Text
    {
        get => string.Concat(TextRuns.Select(r => r.Text));
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            SetTextRuns([new RichTextRun(value, TextRuns is [var first, ..] ? first.Font : ControlText.Font(Sheet.Workbook, Kind))]);
        }
    }

    /// <summary>The pieces of the control's text, each with its font.</summary>
    public IReadOnlyList<RichTextRun> TextRuns
    {
        get
        {
            var (kept, kind) = (Kept, Kind);
            IReadOnlyList<RichTextRun> own = !HasText(kind) ? [] : kept.Stand is { } drawn ? ControlText.Body(drawn) is { } body ? ControlText.Read(body, Sheet.Workbook) : [] : kept.Shape is { } shape ? ControlText.Read(shape, Sheet.Workbook) : [];
            // A button linked to a cell shows what the cell does, in the font the button has.
            return kind == ControlKind.Button && kept.Shape?.Field("FmlaTxbx") is { Length: > 0 } link && LinkedTexts.Text(Sheet, link) is { } shown ? [new RichTextRun(shown, own is [var first, ..] ? first.Font : ControlText.Font(Sheet.Workbook, kind))] : own;
        }
    }

    /// <summary>Gives the control a text of pieces with fonts of their own.</summary>
    public void SetTextRuns(IReadOnlyList<RichTextRun> runs)
    {
        ArgumentNullException.ThrowIfNull(runs);
        Only("text", ControlKind.Button, ControlKind.CheckBox, ControlKind.OptionButton, ControlKind.GroupBox, ControlKind.Label, ControlKind.EditBox, ControlKind.Dialog);
        var written = runs.Where(r => r.Text.Length > 0).ToList();
        var align = TextAlignment;
        var vertical = VerticalTextAlignment;
        Change(kept =>
        {
            if (kept.Stand is { } drawn)
            {
                foreach (var anchor in DrawingAnchors.Others(drawn).Prepend(drawn))
                {
                    ControlText.Write(anchor, written, Sheet.Workbook, Kind);
                    ControlText.Align(anchor, align, vertical);
                }
                kept.Changed("drawing");
            }
            if (kept.Shape is { } shape)
            {
                ControlText.Write(shape, written, align, Kind == ControlKind.Button && Sheet.Kind != SheetKind.Dialog);
                kept.Changed("legacy");
            }
        });
    }

    /// <summary>Where the text stands between the control's sides: Left, Center, Right, Justify or Distributed.</summary>
    public HorizontalAlignment TextAlignment
    {
        get => Kept is { Stand: { } drawn } && ControlText.Body(drawn) != null ? ControlText.Alignment(drawn).Horizontal
            : Kept.Shape?.Field("TextHAlign") is { } said && Enum.TryParse<HorizontalAlignment>(said, out var align) ? align : HorizontalAlignment.Left;
        set => Align(value, VerticalTextAlignment);
    }

    /// <summary>Where the text stands between the control's top and bottom: Top, Center, Bottom, Justify or Distributed.</summary>
    public VerticalAlignment VerticalTextAlignment
    {
        get => Kept is { Stand: { } drawn } && ControlText.Body(drawn) != null ? ControlText.Alignment(drawn).Vertical
            : Kept.Shape?.Field("TextVAlign") is { } said && Enum.TryParse<VerticalAlignment>(said, out var align) ? align : VerticalAlignment.Top;
        set => Align(TextAlignment, value);
    }

    void Align(HorizontalAlignment horizontal, VerticalAlignment vertical)
    {
        Only("text", ControlKind.Button, ControlKind.CheckBox, ControlKind.OptionButton, ControlKind.GroupBox, ControlKind.Label, ControlKind.EditBox);
        if (horizontal is HorizontalAlignment.General or HorizontalAlignment.Fill or HorizontalAlignment.CenterContinuous)
            throw new ArgumentOutOfRangeException(nameof(horizontal), horizontal, "The text of a control stands left, centered, right, justified or distributed.");
        var runs = TextRuns;
        Change(kept =>
        {
            if (kept.Stand is { } drawn)
            {
                foreach (var anchor in DrawingAnchors.Others(drawn).Prepend(drawn))
                    ControlText.Align(anchor, horizontal, vertical);
                kept.Changed("drawing");
            }
            if (kept.Shape is { } shape)
            {
                // The VML says nothing of what is usual: left and at the top.
                shape.Set("TextHAlign", horizontal == HorizontalAlignment.Left ? null : [horizontal.ToString()]);
                shape.Set("TextVAlign", vertical == VerticalAlignment.Top ? null : [vertical.ToString()]);
                ControlText.Write(shape, runs, horizontal, Kind == ControlKind.Button && Sheet.Kind != SheetKind.Dialog);
                kept.Changed("legacy");
            }
        });
    }

    // ---------------------------------------------------------------- the linked cell

    /// <summary>
    /// The cell the control is linked to, as a reference (F1, Data!$C$2) or a name; empty for none. The option buttons of
    /// a group share one. A cell given is written what the control shows, but for an empty one where nothing is on.
    /// </summary>
    public string LinkedCell
    {
        get => Kind == ControlKind.OptionButton ? Group.Select(b => b.Get("fmlaLink")).FirstOrDefault(l => !string.IsNullOrEmpty(l)) ?? "" : Get("fmlaLink") ?? "";
        set
        {
            Only("linked cell", ControlKind.CheckBox, ControlKind.OptionButton, ControlKind.ListBox, ControlKind.DropDown, ControlKind.ScrollBar, ControlKind.Spinner);
            var link = Reference(value);
            var (state, number) = (Kind is ControlKind.CheckBox or ControlKind.OptionButton ? State : ControlState.Off, Kind is ControlKind.CheckBox or ControlKind.OptionButton ? 0 : Shown);
            var on = Kind == ControlKind.OptionButton ? GroupValue : 0;
            Keep();
            if (Kind == ControlKind.OptionButton)
            {
                // The first of the group has the link for all (measured).
                var first = true;
                foreach (var button in Group)
                {
                    var said = first ? link : null;
                    button.Change(_ => button.Put("fmlaLink", said));
                    first = false;
                }
                number = on;
            }
            else
                Change(_ => Put("fmlaLink", link));
            if (link == null)
                return;
            if (Kind == ControlKind.CheckBox)
            {
                if (state != ControlState.Off || Linked is { IsEmpty: false })
                    Write(CellValue(state));
            }
            else if (number != 0 || Linked is { IsEmpty: false })
                Write(number);
        }
    }

    /// <summary>Links the control to a cell that says what it shows, as a file that is read has it: nothing is written into the cell.</summary>
    internal void Tie(string cell)
    {
        if (Reference(cell) is { } link)
            Change(_ => Put("fmlaLink", link));
    }

    /// <summary>A reference as the control keeps it: without its equals sign; what names no cells is taken as it is, as Excel takes it, but for a union.</summary>
    string? Reference(string? reference)
    {
        var text = reference?.Trim().TrimStart('=').Trim() ?? "";
        return text.Length == 0 || Painting.ChartValues.Split(text).Count > 1 ? null : text;
    }

    /// <summary>The first cell of what the link names; null for a link that names none.</summary>
    (Worksheet Sheet, int Row, int Column)? LinkedPlace => ControlCells.Find(Sheet, LinkedCell) is { } cells ? (cells.Sheet, cells.Range.Row, cells.Range.Column) : null;

    /// <summary>What the linked cell holds; null for a control without one.</summary>
    CellValue? Linked => LinkedPlace is { } place ? place.Sheet[place.Row, place.Column] : default(CellValue?);

    /// <summary>
    /// What the linked cell says as a whole number: a number cut off at its point, a text that reads as one, 1 for TRUE,
    /// 0 for FALSE, nothing and an error. Null for any other text, which leaves the control as it was, and without a cell.
    /// </summary>
    int? LinkedNumber
    {
        get
        {
            if (Linked is not { } value)
                return null;
            var number = value.Kind switch
            {
                ValueKind.Number => value.Number,
                ValueKind.Logical => value.Logical ? 1 : 0,
                ValueKind.Text => Sheet.Workbook.Calculator.TryNumber(value.Text, out var read) ? read : double.NaN,
                _ => 0,
            };
            return double.IsNaN(number) ? null : (int)Math.Clamp(Math.Truncate(number), int.MinValue, int.MaxValue);
        }
    }

    void Write(CellValue value)
    {
        if (LinkedPlace is { } place)
            place.Sheet.SetValue(place.Row, place.Column, value);
    }

    static CellValue CellValue(ControlState state) => state switch { ControlState.On => Xlsx.CellValue.From(true), ControlState.Mixed => Xlsx.CellValue.From(CellError.NotAvailable), _ => Xlsx.CellValue.From(false) };

    /// <summary>Lets the control's own settings say what it shows now, which its cell said until now.</summary>
    void Keep()
    {
        switch (Kind)
        {
            case ControlKind.CheckBox:
                Store(State);
                break;
            case ControlKind.OptionButton:
                var on = GroupValue;
                var number = 0;
                foreach (var button in Group)
                    button.Store(++number == on ? ControlState.On : ControlState.Off);
                break;
            case ControlKind.ListBox or ControlKind.DropDown or ControlKind.ScrollBar or ControlKind.Spinner:
                Store(Shown);
                break;
        }
    }

    void Store(ControlState state)
    {
        var said = state switch { ControlState.On => "Checked", ControlState.Mixed => "Mixed", _ => null };
        if (Get("checked") is var had && had != said && !(said == null && had == "Unchecked"))
            Settle(_ => Put("checked", said));
    }

    void Store(int value)
    {
        var name = Kind is ControlKind.ListBox or ControlKind.DropDown ? "sel" : "val";
        if (Number(name, 0) != value)
            Settle(_ => Put(name, Int(value)));
    }

    // ---------------------------------------------------------------- check boxes and option buttons

    /// <summary>
    /// The option buttons that belong together, in the order they were made, by which the linked cell counts them: those
    /// wholly inside the same group box, or those of the sheet that are in none.
    /// </summary>
    public IReadOnlyList<SheetControl> Group
    {
        get
        {
            Only("group", ControlKind.OptionButton);
            return [.. Sheet.Objects.Group(id).Select(button => new SheetControl(Sheet, button))];
        }
    }

    /// <summary>The number of the button that is on among its group's, from 1 on; 0 for none.</summary>
    int GroupValue
    {
        get
        {
            var group = Group;
            foreach (var button in group)
            {
                if (string.IsNullOrEmpty(button.Get("fmlaLink")))
                    continue;
                if (button.LinkedNumber is { } number)
                    return number >= 1 && number <= group.Count ? number : 0;
                break;
            }
            for (var i = 0; i < group.Count; i++)
            {
                if (group[i].Get("checked") == "Checked")
                    return i + 1;
            }
            return 0;
        }
    }

    /// <summary>
    /// Whether a check box or an option button is on. The linked cell of a check box gets TRUE, FALSE or #N/A and is read
    /// so, any number but 0 for on; that of option buttons has the number of the one that is on.
    /// </summary>
    public ControlState State
    {
        get
        {
            switch (Kind)
            {
                case ControlKind.CheckBox:
                    if (Linked is { Kind: ValueKind.Error })
                        return ControlState.Mixed;
                    return LinkedNumber is { } number ? number != 0 || Linked is { Kind: ValueKind.Number, Number: not 0 } ? ControlState.On : ControlState.Off
                        : Get("checked") switch { "Checked" => ControlState.On, "Mixed" => ControlState.Mixed, _ => ControlState.Off };
                case ControlKind.OptionButton:
                    var on = GroupValue;
                    return on > 0 && Sheet.Objects.Group(id)[on - 1] == id ? ControlState.On : ControlState.Off;
                default:
                    return ControlState.Off;
            }
        }
        set
        {
            Only("state", ControlKind.CheckBox, ControlKind.OptionButton);
            if (value is < ControlState.Off or > ControlState.Mixed)
                throw new ArgumentOutOfRangeException(nameof(value));
            if (Kind == ControlKind.OptionButton && value == ControlState.Mixed)
                throw new InvalidOperationException("An option button is on or off.");
            if (State == value)
                return;
            Writable();
            if (Kind == ControlKind.CheckBox)
            {
                Store(value);
                Write(CellValue(value));
                return;
            }
            var group = Group;
            var at = 0;
            for (var i = 0; i < group.Count; i++)
            {
                if (group[i].id == id)
                    at = i + 1;
                group[i].Store(group[i].id == id ? value : ControlState.Off);
            }
            Write(value == ControlState.On ? at : 0);
        }
    }

    /// <summary>
    /// Refuses to change what the control shows where its cell is locked on a protected sheet. Without a cell, and with one
    /// that is not locked, it changes there too, whether the control itself is locked or not (measured).
    /// </summary>
    void Writable()
    {
        if (LinkedPlace is { } place && !place.Sheet.CanEdit(place.Row, place.Column))
            throw new InvalidOperationException(Refusals.Protected);
    }

    // ---------------------------------------------------------------- lists

    /// <summary>The cells a list takes its entries from: the first column of A1:A9, List!$A$1:$A$9, or a name; empty for a list with entries of its own.</summary>
    public string InputRange
    {
        get => Get("fmlaRange") ?? "";
        set
        {
            Only("entries", ControlKind.ListBox, ControlKind.DropDown);
            var range = Reference(value);
            Change(kept =>
            {
                Put("fmlaRange", range);
                if (range != null)
                    ControlProperties.SetItems(kept, []);
                Beyond(kept);
            });
        }
    }

    /// <summary>The entries of a list box or a drop-down list, as they are shown.</summary>
    public IReadOnlyList<string> Items
    {
        get
        {
            if (Kind is not (ControlKind.ListBox or ControlKind.DropDown))
                return [];
            if (InputRange is not { Length: > 0 } range)
                return ControlProperties.Items(Kept);
            if (ControlCells.Find(Sheet, range) is not var (sheet, cells))
                return [];
            return ControlCells.Texts(sheet, cells);
        }
    }

    /// <summary>How many entries a list has.</summary>
    int Count => Kind is not (ControlKind.ListBox or ControlKind.DropDown) ? 0 : InputRange is { Length: > 0 } range ? ControlCells.Find(Sheet, range) is { } cells ? Math.Min(cells.Range.Rows, Most) : 0 : ControlProperties.Items(Kept).Count;

    /// <summary>Gives a list entries of its own in place of those it had or of the cells it took them from.</summary>
    public void SetItems(IEnumerable<string> items)
    {
        ArgumentNullException.ThrowIfNull(items);
        Only("entries", ControlKind.ListBox, ControlKind.DropDown);
        var written = items.ToList();
        var chosen = Shown;
        Change(kept =>
        {
            Put("fmlaRange", null);
            ControlProperties.SetItems(kept, written);
            Put("sel", Int(Math.Min(chosen, written.Count)));
            Beyond(kept);
        });
    }

    /// <summary>Notes in the VML how far the list goes on beyond what it shows, as Excel does: ten entries of a drop-down list.</summary>
    void Beyond(KeptObject kept)
    {
        var shown = Kind == ControlKind.ListBox ? kept.Lines(Drawing.Height * 4 / 3) : 10;
        kept.Shape?.Set("Max", Int(Math.Max(0, Count - shown)));
    }

    /// <summary>How many entries of a list box can be chosen.</summary>
    public ListSelection Selection
    {
        get => Kind != ControlKind.ListBox ? ListSelection.Single : Get("seltype") switch { "multi" => ListSelection.Multiple, "extended" => ListSelection.Extended, _ => ListSelection.Single };
        set
        {
            Only("choice of several entries", ControlKind.ListBox);
            if (value is < ListSelection.Single or > ListSelection.Extended)
                throw new ArgumentOutOfRangeException(nameof(value));
            if (value == Selection)
                return;
            var chosen = Selection == ListSelection.Single ? 0 : Shown;
            Change(_ =>
            {
                Put("seltype", value switch { ListSelection.Multiple => "multi", ListSelection.Extended => "extended", _ => null });
                Put("multiSel", value == ListSelection.Single ? null : "");
                if (value != ListSelection.Single)
                    Put("sel", Int(chosen));
            });
        }
    }

    /// <summary>The numbers of the entries chosen in a list, from 1 on, in their order.</summary>
    public IReadOnlyList<int> SelectedEntries
    {
        get
        {
            if (Kind is not (ControlKind.ListBox or ControlKind.DropDown))
                return [];
            if (Selection == ListSelection.Single)
                return Shown is > 0 and var one ? [one] : [];
            var count = Count;
            return [.. (Get("multiSel") ?? "").Split(',').Select(n => int.TryParse(n.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : 0).Where(n => n > 0 && n <= count).Distinct().Order()];
        }
    }

    /// <summary>Takes an entry of a list into the choice or out of it; the only one of a list that has a single choice.</summary>
    /// <param name="entry">The entry's number, from 1 on.</param>
    public void Select(int entry, bool selected = true)
    {
        Only("entries", ControlKind.ListBox, ControlKind.DropDown);
        if (entry < 1 || entry > Count)
            throw new ArgumentOutOfRangeException(nameof(entry), entry, "The list has no such entry.");
        if (Selection == ListSelection.Single)
            Value = selected ? entry : Shown == entry ? 0 : Shown;
        else
            Choose(selected ? [.. SelectedEntries, entry] : SelectedEntries.Where(e => e != entry));
    }

    /// <summary>Lets a list in which several entries can be chosen have these chosen and no others.</summary>
    internal void SelectOnly(IEnumerable<int> entries) => Choose(entries.Where(e => e >= 1 && e <= Count));

    // Excel writes the numbers the last first.
    void Choose(IEnumerable<int> entries) => Settle(_ => Put("multiSel", string.Join(", ", entries.Distinct().OrderDescending().Select(Int))));

    /// <summary>How many entries a drop-down list shows at once before it scrolls; 8 in a new one.</summary>
    public int DropDownLines
    {
        get => Kind == ControlKind.DropDown ? Math.Max(1, Number("dropLines", 8)) : 0;
        set
        {
            Only("list that drops down", ControlKind.DropDown);
            ArgumentOutOfRangeException.ThrowIfLessThan(value, 1);
            ArgumentOutOfRangeException.ThrowIfGreaterThan(value, Most);
            Change(_ => Put("dropLines", value == 8 && Get("dropLines") == null ? null : Int(value)));
        }
    }

    /// <summary>The number of the first entry a list box shows, from 1 on: how far it is scrolled.</summary>
    public int FirstEntry
    {
        get => Kind == ControlKind.ListBox ? Math.Clamp(Number("val", 0), 0, Math.Max(0, Count - 1)) + 1 : 1;
        set
        {
            Only("entries to scroll", ControlKind.ListBox);
            Settle(_ => Put("val", Int(Math.Clamp(value - 1, 0, Math.Max(0, Count - 1)))));
        }
    }

    // ---------------------------------------------------------------- numbers

    /// <summary>What the control shows as a number, whatever its kind: that of the entry or of the bar.</summary>
    int Shown
    {
        get
        {
            if (Kind is ControlKind.ListBox or ControlKind.DropDown)
            {
                var several = Kind == ControlKind.ListBox && Get("seltype") is "multi" or "extended";
                return Math.Clamp((several ? null : LinkedNumber) ?? Number("sel", 0), 0, Count);
            }
            return Clamp(LinkedNumber ?? Number("val", 0));
        }
    }

    int Clamp(int value) => Math.Max(Minimum, Math.Min(value, Math.Max(Minimum, Maximum)));

    /// <summary>
    /// The number the control has and its linked cell gets: that of a list's chosen entry, from 1 on, 0 for none; where a
    /// scroll bar or a spinner stands; 0, 1 and 2 for a check box or an option button that is off, on or neither. A
    /// number beyond a bar's least and greatest is brought back to them, in the control as in Excel, not in the cell.
    /// </summary>
    public int Value
    {
        get
        {
            if (Kind is ControlKind.CheckBox or ControlKind.OptionButton)
                return (int)State;
            if (Selection != ListSelection.Single)
                throw new InvalidOperationException("A list in which several entries can be chosen has no single value.");
            return Kind is ControlKind.ListBox or ControlKind.DropDown or ControlKind.ScrollBar or ControlKind.Spinner ? Shown : 0;
        }
        set
        {
            if (Kind is ControlKind.CheckBox or ControlKind.OptionButton)
            {
                State = (ControlState)value;
                return;
            }
            Only("value", ControlKind.ListBox, ControlKind.DropDown, ControlKind.ScrollBar, ControlKind.Spinner);
            if (Selection != ListSelection.Single)
                throw new InvalidOperationException("A list in which several entries can be chosen has no single value.");
            var list = Kind is ControlKind.ListBox or ControlKind.DropDown;
            if (value < 0 || value > (list ? Count : Most))
                throw new ArgumentOutOfRangeException(nameof(value), value, list ? "The list has no such entry." : "A scroll bar or spinner counts from 0 to 30000.");
            if (list && value == Shown)
                return;
            Writable();
            if (!list)
                value = Clamp(value);
            Store(value);
            Write(value);
        }
    }

    void Limit(string name, int value, string? usual)
    {
        Only("limits", ControlKind.ScrollBar, ControlKind.Spinner);
        ArgumentOutOfRangeException.ThrowIfNegative(value);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(value, Most);
        var stood = Shown;
        Change(_ => Put(name, Int(value) == usual ? null : Int(value)));
        // A bar that a new limit brings back stays there, and so does its cell (measured: 50 in the cell, a greatest
        // number of 30 makes both 30, and 100 after it leaves them there).
        var shown = Clamp(stood);
        Store(shown);
        if (shown != stood)
            Write(shown);
    }

    /// <summary>The least number a scroll bar or spinner goes to.</summary>
    public int Minimum { get => Bar ? Number("min", 0) : 0; set => Limit("min", value, "0"); }

    /// <summary>The greatest number a scroll bar or spinner goes to.</summary>
    public int Maximum { get => Bar ? Number("max", 0) : 0; set => Limit("max", value, null); }

    /// <summary>How far an arrow of a scroll bar or spinner moves it.</summary>
    public int SmallChange { get => Bar ? Number("inc", 1) : 0; set => Limit("inc", value, "1"); }

    /// <summary>How far a click beside its thumb moves a scroll bar.</summary>
    public int LargeChange { get => Bar ? Number("page", 10) : 0; set => Limit("page", value, null); }

    bool Bar => Kind is ControlKind.ScrollBar or ControlKind.Spinner;

    /// <summary>Whether a scroll bar lies rather than stands: Excel lays a new one that is wider than high.</summary>
    public bool Horizontal => Kind == ControlKind.ScrollBar && Flag("horiz");

    // ---------------------------------------------------------------- what a user does

    /// <summary>
    /// A click on the control: a check box turns on or, from on and from neither, off, and an option button turns on. A
    /// button changes nothing: what it calls is its drawing's Macro.
    /// </summary>
    public void Click()
    {
        if (!Enabled)
            return;
        if (Kind == ControlKind.CheckBox)
            State = State == ControlState.Off ? ControlState.On : ControlState.Off;
        else if (Kind == ControlKind.OptionButton)
            State = ControlState.On;
    }

    /// <summary>A click on an entry of a list, by its number from 1 on: it is chosen, or where several can be taken in or out.</summary>
    public void Choose(int entry)
    {
        if (!Enabled)
            return;
        if (Selection == ListSelection.Multiple)
            Select(entry, !SelectedEntries.Contains(entry));
        else if (Selection == ListSelection.Extended && entry >= 1 && entry <= Count)
            Choose([entry]);
        else
            Select(entry);
    }

    /// <summary>Clicks on the arrows of a scroll bar or spinner: forward by so many small steps, back by a negative number of them.</summary>
    public void Step(int steps) => Move(steps, SmallChange);

    /// <summary>Clicks beside the thumb of a scroll bar: forward by so many large steps, back by a negative number of them.</summary>
    public void Page(int pages) => Move(pages, LargeChange);

    void Move(int times, int change)
    {
        Only("steps", ControlKind.ScrollBar, ControlKind.Spinner);
        if (Enabled)
            Value = Clamp((int)Math.Clamp(Shown + (long)times * change, 0, Most));
    }

    public override string ToString() => $"{Kind} {Name} {Sheet.Name}!{Drawing.Cells}";
}
