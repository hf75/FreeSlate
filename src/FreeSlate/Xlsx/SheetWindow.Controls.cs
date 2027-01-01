using FreeSlate.Rendering;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx;

/// <summary>A piece of a form control that a click works on.</summary>
public enum ControlPart
{
    None,
    /// <summary>The control itself: a button, a check box with its text, the closed field of a drop-down list.</summary>
    Face,
    /// <summary>The arrow at the upper or the left end, which goes back by a small step.</summary>
    Back,
    /// <summary>The arrow at the lower or the right end, which goes on by a small step.</summary>
    Forth,
    /// <summary>A bar's room before its thumb, a click into which goes back by a large step.</summary>
    PageBack,
    /// <summary>A bar's room behind its thumb.</summary>
    PageForth,
    /// <summary>The part of a bar that is drawn along it.</summary>
    Thumb,
    /// <summary>An entry of a list.</summary>
    Entry,
}

// The mouse over form controls and over objects that call a macro or lead somewhere. A click on them is no choice of cells:
// the window carries out what the controls do and says which macro or link is the program's to follow.
public sealed partial class SheetWindow
{
    /// <summary>What the mouse button holds: an object, of a control one of its parts, and how far behind a thumb's beginning.</summary>
    sealed record Hold(SheetDrawing Drawing, SheetControl? Control, ControlPart Part, double Grip, bool List);

    Hold? held;
    bool over;
    double mouseX, mouseY;
    int anchorEntry, lastEntry;

    SheetControl? open;
    int openFirst = 1, openMarked;

    /// <summary>What a pressed control looks like, for the painting.</summary>
    (int Id, ControlPart Part)? Pressed => held is { Control: { } control, List: false } hold && over ? (control.Id, hold.Part) : null;

    /// <summary>The drop-down list whose entries lie open over the window; null for none.</summary>
    public SheetControl? OpenList => open is { } list && Sheet.Objects.Find(list.Id) != null ? list : open = null;

    /// <summary>The number of the entry of the open list that is marked, from 1 on, 0 for none: the one under the mouse, or the one a program marks for its arrow keys.</summary>
    public int MarkedEntry
    {
        get => OpenList != null ? openMarked : 0;
        set
        {
            if (OpenList is not { } list || value < 1 || value > list.Items.Count)
                return;
            openMarked = value;
            // The list goes on where the entry does not show.
            openFirst = Math.Clamp(openFirst, Math.Max(1, value - Lines(list) + 1), value);
        }
    }

    /// <summary>Opens a drop-down list: its entries lie over the window until one is chosen or the list is closed.</summary>
    public void Open(SheetControl list)
    {
        ArgumentNullException.ThrowIfNull(list);
        if (list.Kind != ControlKind.DropDown || !ReferenceEquals(list.Sheet, Sheet))
            throw new ArgumentException("Only a drop-down list of the window's sheet opens.", nameof(list));
        if (!list.Enabled || list.Items.Count == 0)
            return;
        (open, openMarked) = (list, list.Value);
        openFirst = Math.Clamp(openMarked, 1, Math.Max(1, list.Items.Count - Lines(list) + 1));
    }

    public void CloseList() => open = null;

    /// <summary>How many entries of an open list show.</summary>
    static int Lines(SheetControl list) => Math.Clamp(list.Items.Count, 1, Math.Min(list.DropDownLines, 100));

    OpenedList Opened(SheetControl list) => new(openFirst, Lines(list), openMarked);

    /// <summary>Where the entries of the open list lie; null where its control does not show.</summary>
    (double Left, double Top, double Right, double Bottom)? OpenBox(SheetControl list) =>
        Bounds(list.Drawing) is { } at ? ControlPainter.Opened(Current.Device, list, at.X, at.Y, at.Right, at.Bottom, Lines(list), height) : null;

    /// <summary>The items of the open list, over all else in the window.</summary>
    IEnumerable<SceneItem> OpenItems() => OpenList is { } list && OpenBox(list) is { } box ? ControlPainter.OpenOnScreen(Current.Device, list, box, Opened(list)) : [];

    /// <summary>What lies at a place of the open list; null beside it.</summary>
    WindowHit? OpenAt(double x, double y)
    {
        if (OpenList is not { } list || OpenBox(list) is not { } box || x < box.Left || x > box.Right || y < box.Top || y > box.Bottom)
            return null;
        var (part, entry) = ControlPainter.At(Current.Device, list, box.Left, box.Top, box.Right, box.Bottom, x, y, Opened(list));
        return new WindowHit(WindowPart.Drawing, default, list.Drawing) { Control = part, Entry = entry };
    }

    /// <summary>What lies at a place over objects, given as it is drawn, the uppermost first; null for the cells beneath them.</summary>
    WindowHit? ObjectAt(WindowLayout at, double x, double y)
    {
        if (at.Device.Drawings == null || Pane(at, x, y) is not var (rows, columns))
            return null;
        IReadOnlyList<SheetDrawing>? all = null;
        foreach (var (anchor, left, top, right, bottom) in ScreenPainter.Placed(at.Device, at.Flow, rows, columns).Reverse())
        {
            // A turned shape reaches beyond the box it is anchored by, and the mouse meets a line from beside it.
            var reach = anchor.Kept is { Kind: Objects.KeptKind.Control } ? 1 : 2 * Objects.ShapeHits.Reach + (right - left + bottom - top) / 2;
            if (x < left - reach || x >= right + reach || y < top - reach || y >= bottom + reach)
                continue;
            all ??= Sheet.Drawings;
            if (anchor.Index >= all.Count)
                continue;
            var drawing = all[anchor.Index];
            var hit = new WindowHit(WindowPart.Drawing, new CellRef(Math.Max(0, Line(at.Rows, y)), Math.Max(0, Line(at.Columns, LaidOut(at, x)))), drawing);
            var member = anchor.Kept is { Grouped: not null } own ? drawing.AllMembers.FirstOrDefault(m => m.Kept?.Id == own.Id) : null;
            if (anchor.Kept is not { Kind: Objects.KeptKind.Control } control)
            {
                if ((member ?? drawing).At((left, top, right - left, bottom - top), Math.Floor(x) + 0.5, Math.Floor(y) + 0.5, at.Device.Percent / 100, anchor.Among) is not { } met)
                    continue;
                return ReferenceEquals(met, drawing) ? hit : hit with { Member = met };
            }
            hit = hit with { Member = member };
            var (part, entry) = ControlPainter.At(at.Device, new SheetControl(Sheet, control.Id), left, top, right, bottom, Math.Clamp(x, left, right), Math.Clamp(y, top, bottom));
            // Within a group box lies what it holds, or the cells.
            if (part != ControlPart.None)
                return hit with { Control = part, Entry = entry };
        }
        return null;
    }

    /// <summary>The anchor of the object the mouse meets at a place, given as it is drawn, and where it lies; null for none.</summary>
    (SheetDrawings.Anchor? Anchor, double Left, double Top, double Right, double Bottom) Topmost(WindowLayout at, double x, double y)
    {
        if (ObjectAt(at, x, y)?.Drawing is not { } met || Pane(at, x, y) is not var (rows, columns))
            return default;
        var index = met.Index;
        return ScreenPainter.Placed(at.Device, at.Flow, rows, columns).FirstOrDefault(p => p.Anchor.Index == index);
    }

    // ---------------------------------------------------------------- the button of the mouse

    /// <summary>
    /// A button of the mouse goes down at a place. What a form control does then it does: an arrow steps, an entry
    /// is chosen, a drop-down list opens; a button is drawn pressed. An ActiveX control gets the keys (<see cref="Key"/>) and
    /// does what one of a dialog does; the macros that hear it run where an application allows them. An object that calls a macro or leads somewhere waits
    /// for the button to go up (<see cref="Release"/>). True where such an object took the press; anywhere else it is the
    /// program's, to choose cells or an object. A program begins a step of the workbook's History before it, and shows
    /// the picture anew after it.
    /// </summary>
    /// <remarks>
    /// The right button and the one in the middle work no form control: they choose it as they do a shape, whose menu the program shows, and no macro is called, so the press is
    /// the program's. An ActiveX control that runs takes them, its macros hear MouseDown and MouseUp with the button's number, and no menu of the sheet comes up over it.
    /// What the other buttons do over a form control is known from use, not measured: the menu would have come up on the screen.
    /// </remarks>
    /// <param name="extend">Whether the Shift key is held: a list in which several entries can be chosen takes all from the last one clicked to this.</param>
    /// <param name="toggle">Whether the Ctrl key is held: such a list takes the entry in or out and leaves the others.</param>
    /// <param name="twice">Whether it is the second press of a double click, which chooses a word in the text of an ActiveX control.</param>
    /// <param name="button">The button.</param>
    /// <exception cref="InvalidOperationException">The control's cell is locked on a protected sheet.</exception>
    public bool Press(double x, double y, bool extend = false, bool toggle = false, bool twice = false, FormMouseButton button = FormMouseButton.Left)
    {
        (held, mouseX, mouseY) = (null, x, y);
        var left = button == FormMouseButton.Left;
        if (OpenList != null && !left)
        {
            // Over the open list the other buttons do nothing; beside it they close it.
            if (OpenAt(x, y) != null)
                return true;
            CloseList();
        }
        if (OpenList is { } list)
        {
            if (OpenAt(x, y) is not { } inside)
            {
                // Beside the open list the press closes it, and does nothing else.
                CloseList();
                return true;
            }
            (held, over) = (new Hold(list.Drawing, list, inside.Control, inside.Control == ControlPart.Thumb ? Grip(list, x, y, true) : 0, true), true);
            if (inside.Entry > 0)
                openMarked = inside.Entry;
            else
                Turn();
            return true;
        }
        if (PressDropped(x, y, Held(extend, toggle), button))
            return true;
        var hit = HitTest(x, y);
        if (PressActiveX(hit, x, y, Held(extend, toggle), twice, button))
            return true;
        if (!left || hit.Drawing is not { } drawing)
            return false;
        if ((hit.Member ?? drawing).Control is not { Kind: not (ControlKind.Label or ControlKind.GroupBox) } control)
        {
            // A label and a group box do nothing of their own: a click on them chooses them as it does a shape (measured).
            if (hit.Macro.Length == 0 && hit.Link == null)
                return false;
            (held, over) = (new Hold(hit.Member ?? drawing, null, ControlPart.Face, 0, false), true);
            return true;
        }
        if (!control.Enabled)
            return true;
        (held, over) = (new Hold(hit.Member ?? drawing, control, hit.Control, hit.Control == ControlPart.Thumb ? Grip(control, x, y, false) : 0, false), true);
        switch (control.Kind)
        {
            case ControlKind.DropDown:
                held = null;
                Open(control);
                break;
            case ControlKind.ListBox when hit.Entry > 0:
                Choose(control, hit.Entry, extend, toggle);
                // An entry taken in or out with Ctrl is that alone, wherever the mouse goes on to.
                lastEntry = toggle ? -1 : hit.Entry;
                break;
            case ControlKind.ListBox or ControlKind.ScrollBar or ControlKind.Spinner:
                Turn();
                break;
        }
        return true;
    }

    void Choose(SheetControl list, int entry, bool extend, bool toggle)
    {
        if (list.Selection == ListSelection.Extended && extend && anchorEntry > 0)
        {
            list.SelectOnly(Enumerable.Range(Math.Min(anchorEntry, entry), Math.Abs(anchorEntry - entry) + 1));
            return;
        }
        anchorEntry = entry;
        if (list.Selection == ListSelection.Extended && toggle)
            list.Select(entry, !list.SelectedEntries.Contains(entry));
        else if (list.Selection != ListSelection.Single || list.Value != entry)
            list.Choose(entry);
    }

    /// <summary>
    /// The mouse goes to a place, its button held or not: a thumb held goes with it, a list held chooses the entries it
    /// comes over, an open list marks the one beneath it. True where the window's picture changed.
    /// </summary>
    public bool Move(double x, double y)
    {
        (mouseX, mouseY) = (x, y);
        if (MoveActiveX(x, y) is { } changed)
            return changed;
        if (held is not { } hold)
        {
            if (OpenAt(x, y) is not { Entry: > 0 and var entry } || entry == openMarked)
                return false;
            openMarked = entry;
            return true;
        }
        if (hold.List)
        {
            if (hold.Part == ControlPart.Thumb)
                return Drag(hold);
            if (OpenAt(x, y) is not { Entry: > 0 and var marked } || hold.Part != ControlPart.Entry || marked == openMarked)
                return false;
            openMarked = marked;
            return true;
        }
        if (hold.Part == ControlPart.Thumb)
            return Drag(hold);
        var hit = HitTest(x, y);
        var (was, now) = (over, Same(hit, hold));
        over = now;
        if (hold.Control is { Kind: ControlKind.ListBox } list && hold.Part == ControlPart.Entry && now && hit.Entry > 0 && lastEntry > 0 && hit.Entry != lastEntry)
        {
            lastEntry = hit.Entry;
            if (list.Selection == ListSelection.Extended && anchorEntry > 0)
            {
                list.SelectOnly(Enumerable.Range(Math.Min(anchorEntry, hit.Entry), Math.Abs(anchorEntry - hit.Entry) + 1));
                return true;
            }
            if (list.Selection == ListSelection.Single && list.Value != hit.Entry)
            {
                list.Choose(hit.Entry);
                return true;
            }
        }
        return was != now;
    }

    /// <summary>Whether what lies under the mouse is what its button holds.</summary>
    static bool Same(WindowHit hit, Hold hold) =>
        (hit.Member ?? hit.Drawing) is { } met && (hold.Control is { } control ? met.Control?.Id == control.Id && (hit.Control == hold.Part || control.Kind is not (ControlKind.ScrollBar or ControlKind.Spinner or ControlKind.ListBox)) : met.IsSame(hold.Drawing));

    /// <summary>
    /// The button is held on: an arrow or the room of a bar goes on stepping while the mouse is over it. A program calls it
    /// by a timer. True where the window's picture changed.
    /// </summary>
    public bool Repeat()
    {
        if (grasped is { Form: { Dialog.RepeatDelay: > 0 } form })
            return Work(form, d => d.RepeatAsync());
        if (held is not { Part: ControlPart.Back or ControlPart.Forth or ControlPart.PageBack or ControlPart.PageForth } hold)
            return false;
        var hit = hold.List ? OpenAt(mouseX, mouseY) : HitTest(mouseX, mouseY);
        return hit is { } at && Same(at, hold) && Turn();
    }

    /// <summary>
    /// The button of the mouse goes up. A check box and an option button turn where the mouse is still over them, an entry
    /// of an open list is chosen, which closes it. Returns the object whose macro the program is to run now, or whose
    /// link it is to follow; null for none.
    /// </summary>
    public SheetDrawing? Release(double x, double y)
    {
        if (ReleaseActiveX(x, y))
            return null;
        Move(x, y);
        if (held is not { } hold)
            return null;
        held = null;
        var control = hold.Control;
        if (hold.List)
        {
            if (hold.Part != ControlPart.Entry || OpenAt(x, y) is not { Entry: > 0 and var entry })
                return null;
            CloseList();
            control!.Choose(entry);
        }
        else if (control is { Kind: ControlKind.ListBox or ControlKind.ScrollBar or ControlKind.Spinner })
        {
            if (control.Kind == ControlKind.ListBox && hold.Part != ControlPart.Entry)
                return null;
        }
        else if (!over)
            return null;
        else
            control?.Click();
        return hold.Drawing.Macro.Length > 0 || hold.Drawing.Link != null ? hold.Drawing : null;
    }

    /// <summary>Lets an arrow or the room of a bar that is held take a step; false where nothing went on.</summary>
    bool Turn()
    {
        if (held is not { Control: { } control } hold)
            return false;
        var (back, page) = (hold.Part is ControlPart.Back or ControlPart.PageBack, hold.Part is ControlPart.PageBack or ControlPart.PageForth);
        if (!page && hold.Part is not (ControlPart.Back or ControlPart.Forth))
            return false;
        if (hold.List || control.Kind == ControlKind.ListBox)
        {
            var (count, shown) = (control.Items.Count, Shows(control, hold.List));
            var first = hold.List ? openFirst : control.FirstEntry;
            return Scroll(control, hold.List, Math.Clamp(first + (back ? -1 : 1) * (page ? Math.Max(1, shown - 1) : 1), 1, Math.Max(1, count - shown + 1)));
        }
        var was = control.Value;
        // The upper arrow of a spinner goes on, that of a scroll bar goes back.
        if (page)
            control.Page(back ? -1 : 1);
        else
            control.Step(back != (control.Kind == ControlKind.Spinner) ? -1 : 1);
        return control.Value != was;
    }

    /// <summary>How many entries a list box or an open list shows.</summary>
    static int Shows(SheetControl list, bool opened) => opened ? Lines(list) : list.Kept.Lines(list.Drawing.Height * 4 / 3);

    bool Scroll(SheetControl list, bool opened, int first)
    {
        if (first == (opened ? openFirst : list.FirstEntry))
            return false;
        if (opened)
            openFirst = first;
        else
            list.FirstEntry = first;
        return true;
    }

    /// <summary>The wheel turns while a drop-down list is open, whose entries go by three lines a notch, as in every list of Windows (not measured of Excel's); null where none is open.</summary>
    bool? WheelOpenList(double x, double y, int notches)
    {
        if (OpenList is not { } list)
            return null;
        var changed = Scroll(list, true, (int)Math.Clamp(openFirst + 3L * notches, 1, Math.Max(1, list.Items.Count - Shows(list, true) + 1)));
        // The entry that comes to lie under the mouse is marked.
        if (changed && OpenAt(x, y) is { Entry: > 0 and var entry })
            openMarked = entry;
        return changed;
    }

    /// <summary>The place in the window of a control or of its open list.</summary>
    (double Left, double Top, double Right, double Bottom)? Place(SheetControl control, bool opened) => opened ? OpenBox(control) : Bounds(control.Drawing) is { } at ? (at.X, at.Y, at.Right, at.Bottom) : null;

    double Grip(SheetControl control, double x, double y, bool opened) =>
        Place(control, opened) is var (left, top, right, bottom) ? ControlPainter.GripAt(Current.Device, control, left, top, right, bottom, x, y, opened ? Opened(control) : null) : 0;

    /// <summary>Lets a thumb that is held go where the mouse is.</summary>
    bool Drag(Hold hold)
    {
        var control = hold.Control!;
        if (Place(control, hold.List) is not var (left, top, right, bottom)
            || ControlPainter.ShareAt(Current.Device, control, left, top, right, bottom, mouseX, mouseY, hold.Grip, hold.List ? Opened(control) : null) is not { } share)
            return false;
        if (hold.List || control.Kind == ControlKind.ListBox)
            return Scroll(control, hold.List, 1 + (int)Math.Round(share * Math.Max(0, control.Items.Count - Shows(control, hold.List))));
        var value = control.Minimum + (int)Math.Round(share * Math.Max(0, control.Maximum - control.Minimum));
        if (value == control.Value)
            return false;
        control.Value = value;
        return true;
    }
}
