using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba.Dialogs;

/// <summary>The parts of a control the mouse can press.</summary>
enum FormPart
{
    None,

    /// <summary>The control as a whole: a button, a check box, a picture.</summary>
    Whole,

    /// <summary>The text of a text box, the rows of a list, a tab.</summary>
    Text, Row, Tab,

    /// <summary>The button that drops a list.</summary>
    Drop,

    /// <summary>Scroll bars, down and across: the arrows at the beginning and the end, the ground before and behind the thumb, the thumb.</summary>
    Up, PageUp, Thumb, PageDown, Down,
    Left, PageLeft, ThumbAcross, PageRight, Right,
}

// What the mouse does. The order of events was measured with tests/corpus/xlsx/questions/vba/vbaforms/06-mouse.bas; for the clicks on list boxes and on the tabs of a
// multipage, which could not be measured from outside, it is that of the keys: Change, Click, the update.
sealed partial class Dialog
{
    /// <summary>What was pressed, and where the mouse is in it.</summary>
    internal (FormControl? Control, FormPart Part, int Index) Pressed { get; private set; }

    FormMouseButton pressedBy;
    bool isDoubled, isInside;
    int grip, startValue;

    /// <summary>The place of the mouse when it was last moved.</summary>
    int mouseX, mouseY;
    FormModifiers mouseModifiers;

    /// <summary>The control under the mouse.</summary>
    internal FormControl? Hovered { get; private set; }

    internal int Pointer { get; private set; }

    internal VbaPicture? PointerPicture { get; private set; }

    /// <summary>The combo box whose list is open.</summary>
    internal FormControl? Dropped { get; private set; }

    /// <summary>The row of the open list the mouse or the keys stand on.</summary>
    internal int DroppedRow { get; private set; } = -1;

    internal ValueTask DoAsync(Func<ValueTask> work) => all.DoAsync(async () =>
    {
        // While a modal dialog is open the user reaches no other.
        if (IsVisible && (all.Modal is not { } modal || modal == this))
            await work();
    });

    internal async ValueTask ComeToFrontAsync()
    {
        if (all.Front == this || Document != null)
            return;
        if (all.Front is { IsVisible: true } before)
            await before.Root.RaiseAsync("Deactivate");
        all.Front = this;
        await Root.RaiseAsync("Activate");
    }

    // ---------------------------------------------------------------- what is where

    /// <summary>The control at a place, the front one of several; the dialog itself where there is none. Null over one that cannot be used.</summary>
    internal FormControl? At(int x, int y)
    {
        var holder = Root;
        while (true)
        {
            FormControl? found = null;
            foreach (var control in Enumerable.Reverse(holder.Controls))
            {
                if (!control.IsSeen || !FormSizes.InWindow(control).Has(x, y))
                    continue;
                found = control;
                break;
            }
            if (found == null)
                return holder.Kind == VbaControlKind.Page ? holder.Holder : holder;
            if (!found.IsEnabled)
                return null;
            if (found.Kind == VbaControlKind.MultiPage)
            {
                if (found.Tabs!.FrontPage is not { } page || !FormSizes.InWindow(page).Has(x, y))
                    return found;
                holder = page;
            }
            else if (found.Kind == VbaControlKind.Frame && InsideOf(found).Has(x, y))
                holder = found;
            else
                return found;
        }
    }

    /// <summary>The inside of a frame or the dialog in the window, without border and scroll bars.</summary>
    internal static FormArea InsideOf(FormControl holder)
    {
        var (left, top, scale) = FormSizes.Placed(holder);
        var inside = FormSizes.Inside(holder);
        return new((int)Math.Floor(left + inside.X * scale + 0.5), (int)Math.Floor(top + inside.Y * scale + 0.5), (int)(inside.Width * scale + 0.5), (int)(inside.Height * scale + 0.5));
    }

    // ---------------------------------------------------------------- pressing

    internal async ValueTask PressAsync(int x, int y, FormMouseButton button, FormModifiers modifiers, int clicks)
    {
        (mouseX, mouseY, mouseModifiers) = (x, y, modifiers);
        if (Dropped is { } open)
        {
            var list = FormSizes.ListInWindow(open);
            if (list.Has(x, y))
            {
                Pressed = (open, FormParts.InDropped(open, x, y, out var row), row);
                if (Pressed.Part is not (FormPart.Row or FormPart.None))
                    await PressBarAsync(open, x, y);
                return;
            }
            var isOwn = FormSizes.InWindow(open).Has(x, y) && FormParts.Of(open, x, y, out _) == FormPart.Drop;
            await CloseListAsync();
            if (isOwn)
                return;
        }
        if (At(x, y) is not { } control)
            return;
        var part = FormParts.Of(control, x, y, out var index);
        if (control.Tabs != null && part == FormPart.Tab && control.Tabs.Items[index] is not { IsUsable: true })
            return;
        // Over a tab strip and a multipage the mouse is told first, with the tab, and the focus comes after (measured).
        var isTabbed = control.Tabs != null;
        if (isTabbed && clicks < 2)
            await MouseAsync(control, "MouseDown", x, y, button, modifiers);
        var hadFocus = Focus == control;
        (Pressed, pressedBy, isDoubled, isInside) = ((control, part, index), button, clicks >= 2, true);
        if (control.TakesFocus && control.Kind != VbaControlKind.Frame && !hadFocus && (control.Kind != VbaControlKind.CommandButton || control.TakesFocusOnClick) && !await FocusAsync(control))
        {
            Pressed = default;
            return;
        }
        if (!IsLoaded || !IsVisible)
            return;
        if (clicks < 2 && !isTabbed && control.Bar == null)
            await MouseAsync(control, "MouseDown", x, y, button, modifiers);
        if (button != FormMouseButton.Left || Pressed.Control != control)
            return;
        if (clicks >= 2 && control.Bar == null && part is not (FormPart.Up or FormPart.Down or FormPart.PageUp or FormPart.PageDown or FormPart.Left or FormPart.Right or FormPart.PageLeft or FormPart.PageRight or FormPart.Drop))
        {
            var cancel = new ReturnValue(ReturnValue.OfBoolean, false);
            await RaiseClickAsync(control, "DblClick", index, cancel);
            if (part == FormPart.Text && control.Edit is { } text && !cancel.IsTrue)
            {
                var (start, end) = text.WordAt(FormParts.TextIndex(control, x, y));
                text.Select(start, end);
            }
            control.Show();
            return;
        }
        switch (part)
        {
            case FormPart.Text when control.Edit is { } edit:
                edit.Go(FormParts.TextIndex(control, x, y), (modifiers & FormModifiers.Shift) != 0);
                break;
            case FormPart.Drop:
                await DropAsync(control);
                break;
            case FormPart.Row:
                await PickAsync(control, index, modifiers, true);
                break;
            case FormPart.Tab:
                await control.Tabs!.GoAsync(control.Tabs.Items[index]);
                break;
            case FormPart.Whole or FormPart.None:
                break;
            default:
                await PressBarAsync(control, x, y);
                break;
        }
        control.Show();
    }

    /// <summary>MouseDown, MouseMove, MouseUp: the button, the keys held down, and the place in the control in points.</summary>
    async ValueTask MouseAsync(FormControl control, string name, int x, int y, FormMouseButton button, FormModifiers modifiers)
    {
        if (control.Bar != null)
            return;
        var area = control.Kind == VbaControlKind.Form ? default : FormSizes.InWindow(control);
        VbaValue[] arguments = [VbaValue.Integer((short)button), VbaValue.Integer((short)modifiers), FormControl.Single(FormSizes.PointsOf(x - area.X)), FormControl.Single(FormSizes.PointsOf(y - area.Y))];
        if (control.Tabs != null)
            arguments = [TabAt(control, x, y), .. arguments];
        await control.RaiseAsync(name, arguments);
    }

    /// <summary>The tab at a place; -1 beside the tabs (measured).</summary>
    static int TabAt(FormControl control, int x, int y) => FormParts.Of(control, x, y, out var index) == FormPart.Tab ? index : -1;

    ValueTask RaiseClickAsync(FormControl control, string name, int index, params VbaValue[] arguments) =>
        control.RaiseAsync(name, control.Tabs != null ? [index >= 0 ? index : control.Tabs.Index, .. arguments] : arguments);

    // ---------------------------------------------------------------- moving

    internal async ValueTask MoveAsync(int x, int y, FormModifiers modifiers)
    {
        (mouseX, mouseY, mouseModifiers) = (x, y, modifiers);
        if (Dropped is { } open)
        {
            var list = FormSizes.ListInWindow(open);
            if (Pressed.Control == open && Pressed.Part is FormPart.Thumb or FormPart.ThumbAcross)
                await DragThumbAsync(open, x, y);
            else if (list.Has(x, y) && FormParts.InDropped(open, x, y, out var row) == FormPart.Row && row != DroppedRow)
            {
                DroppedRow = row;
                Window.Touch(open);
            }
            if (list.Has(x, y))
                return;
        }
        var control = Pressed.Control ?? At(x, y);
        if (Hovered != control)
        {
            Hovered = control;
            Window.Touch(Root);
        }
        SetPointer(control, x, y);
        if (control == null)
            return;
        await MouseAsync(control, "MouseMove", x, y, Pressed.Control != null ? pressedBy : 0, modifiers);
        if (Pressed.Control != control || pressedBy != FormMouseButton.Left || isDoubled)
            return;
        var area = FormSizes.InWindow(control);
        switch (Pressed.Part)
        {
            case FormPart.Text:
                control.Edit!.Go(FormParts.TextIndex(control, x, y), true);
                break;
            case FormPart.Thumb or FormPart.ThumbAcross:
                await DragThumbAsync(control, x, y);
                break;
            case FormPart.Row:
                if (FormParts.Of(control, x, y, out var row) == FormPart.Row && row != control.Rows!.Index)
                    await PickAsync(control, row, modifiers, false);
                break;
            case FormPart.Whole:
                if (area.Has(x, y) != isInside)
                {
                    isInside = !isInside;
                    control.Show();
                }
                break;
        }
    }

    /// <summary>Whether a button or a box is drawn as pushed in: pressed, and the mouse still over it.</summary>
    internal bool IsPushed(FormControl control) => Pressed.Control == control && isInside && pressedBy == FormMouseButton.Left && Pressed.Part == FormPart.Whole || spaceOn == control;

    void SetPointer(FormControl? control, int x, int y)
    {
        Pointer = 0;
        PointerPicture = null;
        for (var c = control; c != null; c = c.Holder)
        {
            if (c.MousePointer == 0)
                continue;
            (Pointer, PointerPicture) = (c.MousePointer, c.MousePointer == 99 ? c.MouseIcon : null);
            return;
        }
        if (control?.Edit != null && control.Rows is not { Style: 2 } && FormParts.Of(control, x, y, out _) == FormPart.Text)
            Pointer = 3;
    }

    // ---------------------------------------------------------------- letting go

    internal async ValueTask ReleaseAsync(int x, int y, FormMouseButton button, FormModifiers modifiers)
    {
        (mouseX, mouseY, mouseModifiers) = (x, y, modifiers);
        var (control, part, index) = Pressed;
        if (control == null || Dropped == control && part is FormPart.Row or FormPart.None && FormSizes.ListInWindow(control).Has(x, y))
        {
            Pressed = default;
            if (Dropped is { } open && FormSizes.ListInWindow(open) is var list && list.Has(x, y) && FormParts.InDropped(open, x, y, out var row) == FormPart.Row)
                await TakeDroppedAsync(row);
            return;
        }
        var wasInside = isInside && (part != FormPart.Whole || FormSizes.InWindow(control).Has(x, y));
        var wasDoubled = isDoubled;
        Pressed = default;
        control.Show();
        await MouseAsync(control, "MouseUp", x, y, button, modifiers);
        if (!IsLoaded || button != FormMouseButton.Left || pressedBy != button)
            return;
        switch (part)
        {
            case FormPart.Whole when wasInside:
                await ClickAsync(control, wasDoubled);
                break;
            case FormPart.Tab when !wasDoubled:
                await RaiseClickAsync(control, "Click", index);
                break;
            case FormPart.Row:
                await control.UpdateAsync();
                break;
            case FormPart.Thumb or FormPart.ThumbAcross when control.Bar is { } bar && bar.Value != startValue:
                await control.RaiseAsync("Change");
                break;
        }
    }

    /// <summary>What a click does to a control, by the mouse, the space bar or its letter.</summary>
    async ValueTask ClickAsync(FormControl control, bool isDoubled = false)
    {
        switch (control.Kind)
        {
            case VbaControlKind.CheckBox or VbaControlKind.ToggleButton when !control.IsLocked:
                await control.ChooseAsync(Next(control));
                await control.UpdateAsync();
                break;
            case VbaControlKind.OptionButton when !control.IsLocked:
                await control.ChooseAsync(true);
                await control.UpdateAsync();
                break;
            case VbaControlKind.CheckBox or VbaControlKind.ToggleButton or VbaControlKind.OptionButton:
                break;
            default:
                if (!isDoubled)
                    await control.RaiseAsync("Click");
                break;
        }
    }

    /// <summary>What comes after a state: with three of them off, neither, on.</summary>
    static bool? Next(FormControl control) => control.State switch { true => control.IsTripleState ? null : false, false => true, _ => control.IsTripleState ? false : true };

    // ---------------------------------------------------------------- lists

    /// <summary>The user chooses a row: with the mouse at once when the button goes down.</summary>
    async ValueTask PickAsync(FormControl control, int row, FormModifiers modifiers, bool isFirst)
    {
        var rows = control.Rows!;
        if (control.IsLocked || row < 0 || row >= rows.Items.Count)
            return;
        if (rows.MultiSelect == 0)
        {
            await rows.GoAsync(row);
            return;
        }
        if (rows.MultiSelect == 1)
        {
            if (!isFirst)
                return;
            rows.Index = row;
            await rows.SelectAsync(row, !rows.Items[row].IsSelected);
            return;
        }
        await rows.ExtendAsync(row, (modifiers & FormModifiers.Shift) != 0 || !isFirst, (modifiers & FormModifiers.Control) != 0);
    }

    /// <summary>The button of a combo box is pressed: the program hears it, then the list opens; the same again closes it (measured: DropButtonClick both times).</summary>
    async ValueTask DropAsync(FormControl control)
    {
        if (Dropped == control)
        {
            await CloseListAsync();
            return;
        }
        await OpenListAsync(control);
    }

    internal async ValueTask OpenListAsync(FormControl control)
    {
        if (Dropped == control || control.Edit == null)
            return;
        await CloseListAsync();
        if (control.Rows == null)
        {
            // A text box with a button has no list: the program shows what it likes.
            await control.RaiseAsync("DropButtonClick");
            return;
        }
        await control.RaiseAsync("DropButtonClick");
        if (!IsLoaded || !control.IsReachable)
            return;
        control.Rows.ReadAgain();
        (Dropped, DroppedRow) = (control, control.Rows.Index);
        // The row that is chosen stands at the top as far as there are rows below (measured).
        control.Rows.Top = Math.Max(0, control.Rows.Index);
        control.Rows.Scrolled();
        Window.Touch(control);
    }

    /// <summary>Closes an open list without choosing anything of it.</summary>
    internal async ValueTask CloseListAsync()
    {
        if (Dropped is not { } control)
            return;
        CloseList();
        await control.RaiseAsync("DropButtonClick");
    }

    internal void CloseList()
    {
        if (Dropped is not { } control)
            return;
        (Dropped, DroppedRow) = (null, -1);
        Window.Touch(control);
    }

    /// <summary>A row of the open list is taken: the list closes, the box has its text.</summary>
    async ValueTask TakeDroppedAsync(int row)
    {
        if (Dropped is not { } control)
            return;
        CloseList();
        if (!control.IsLocked && row >= 0 && row < control.Rows!.Items.Count)
        {
            await control.Rows.ChooseAsync(row);
            if (control.Rows.Style != 2)
                control.Edit!.Select(0, control.Edit.Text.Length);
        }
        await control.RaiseAsync("DropButtonClick");
    }

    // ---------------------------------------------------------------- scrolling

    /// <summary>After how long what is held down goes a step further: half a second at first, then the control's own rhythm.</summary>
    internal int RepeatDelay => Pressed.Control == null || pressedBy != FormMouseButton.Left ? 0 : Pressed.Part switch
    {
        FormPart.Up or FormPart.Down or FormPart.Left or FormPart.Right or FormPart.PageUp or FormPart.PageDown or FormPart.PageLeft or FormPart.PageRight => Math.Max(10, (Pressed.Control.Bar?.Delay ?? 50) * (repeats == 0 ? 5 : 1)),
        FormPart.Text or FormPart.Row => 50,
        _ => 0,
    };

    int repeats;

    internal async ValueTask RepeatAsync()
    {
        if (Pressed.Control is not { } control || RepeatDelay == 0)
            return;
        repeats++;
        var area = FormSizes.InWindow(control);
        if (Pressed.Part is FormPart.Text or FormPart.Row)
        {
            // Beyond the edge the text or the list goes on.
            if (!area.Has(mouseX, mouseY))
                await MoveAsync(mouseX, mouseY, mouseModifiers);
            return;
        }
        await StepAsync(control);
    }

    async ValueTask PressBarAsync(FormControl control, int x, int y)
    {
        (repeats, startValue) = (0, control.Bar?.Value ?? 0);
        if (Pressed.Part is FormPart.Thumb or FormPart.ThumbAcross)
        {
            grip = FormParts.GripOf(control, Pressed.Part == FormPart.ThumbAcross, x, y, Dropped == control);
            return;
        }
        await StepAsync(control);
    }

    /// <summary>One step of the part of a scroll bar that is pressed.</summary>
    async ValueTask StepAsync(FormControl control)
    {
        var (down, page) = Pressed.Part switch
        {
            FormPart.Up or FormPart.Left => (false, false),
            FormPart.Down or FormPart.Right => (true, false),
            FormPart.PageUp or FormPart.PageLeft => (false, true),
            _ => (true, true),
        };
        var across = Pressed.Part >= FormPart.Left;
        if (control.Kind == VbaControlKind.SpinButton)
        {
            // Above is more, and so is the right.
            await control.Bar!.SpinAsync(across ? down : !down);
            return;
        }
        if (control.Bar is { } bar)
        {
            await bar.StepAsync(down, page);
            return;
        }
        if (control.Tabs is { } tabs)
        {
            tabs.First = Math.Clamp(tabs.First + (down ? 1 : -1), 0, Math.Max(0, tabs.Items.Count - 1));
            control.Show();
            return;
        }
        await ScrollAsync(control, across, down ? 1 : -1, page);
    }

    /// <summary>Scrolls a text, a list or a holder by so many lines or pages.</summary>
    async ValueTask ScrollAsync(FormControl control, bool across, int steps, bool page)
    {
        if (control.View is { } view)
        {
            for (var i = Math.Abs(steps); i > 0; i--)
            {
                var action = (page ? 3 : 1) + (steps > 0 ? 1 : 0);
                await view.ScrollAsync(across ? action : 0, across ? 0 : action);
            }
            return;
        }
        if (control.Rows is { } rows && (control.Edit == null || Dropped == control))
        {
            if (across)
                rows.ScrollX = Math.Clamp(rows.ScrollX + steps * (page ? FormSizes.ListOf(control).Width : 8), 0, Math.Max(0, FormSizes.WidthOfRows(control) - FormSizes.ListOf(control).Width));
            else
                rows.Top = Math.Clamp(rows.Top + steps * (page ? Math.Max(1, rows.Seen - 1) : 1), 0, Math.Max(0, rows.Items.Count - rows.Seen));
            control.Show();
            return;
        }
        if (control.Edit is not { } edit)
            return;
        if (across)
            edit.ScrollX = Math.Clamp(edit.ScrollX + steps * (page ? FormSizes.TextOf(control).Width : 8), 0, Math.Max(0, edit.Widest - FormSizes.TextOf(control).Width));
        else
        {
            var seen = edit.LinesSeen;
            edit.FirstLine = Math.Clamp(edit.FirstLine + steps * (page ? Math.Max(1, seen - 1) : 1), 0, Math.Max(0, edit.Lines.Count - seen));
        }
        control.Show();
    }

    /// <summary>The thumb is pulled: Scroll is raised for each new number, Change only when it is let go (measured).</summary>
    async ValueTask DragThumbAsync(FormControl control, int x, int y)
    {
        var across = Pressed.Part == FormPart.ThumbAcross;
        var share = FormParts.ShareOf(control, across, x, y, grip, Dropped == control);
        if (control.Bar is { } bar)
        {
            var value = bar.Within(bar.Min + (long)(share * ((double)bar.Max - bar.Min)));
            if (value == bar.Value)
                return;
            bar.Value = value;
            control.Changed();
            await control.RaiseAsync("Scroll");
            return;
        }
        if (control.View is { } view)
        {
            var (width, height) = view.Inside;
            var left = across ? (int)(share * Math.Max(0, view.ScrollWidth - width)) : view.ScrollLeft;
            var top = across ? view.ScrollTop : (int)(share * Math.Max(0, view.ScrollHeight - height));
            await view.ScrollAsync(left, top, 7, 7);
            return;
        }
        if (control.Rows is { } rows && (control.Edit == null || Dropped == control))
        {
            if (across)
                rows.ScrollX = (int)Math.Round(share * Math.Max(0, FormSizes.WidthOfRows(control) - FormSizes.ListOf(control).Width));
            else
                rows.Top = (int)Math.Round(share * Math.Max(0, rows.Items.Count - rows.Seen));
        }
        else if (control.Edit is { } edit)
        {
            if (across)
                edit.ScrollX = (int)Math.Round(share * Math.Max(0, edit.Widest - FormSizes.TextOf(control).Width));
            else
                edit.FirstLine = (int)Math.Round(share * Math.Max(0, edit.Lines.Count - edit.LinesSeen));
        }
        control.Show();
    }

    /// <summary>The wheel scrolls what is under the mouse, or what holds it.</summary>
    internal async ValueTask WheelAsync(int x, int y, int lines)
    {
        if (Dropped is { } open)
        {
            await ScrollAsync(open, false, lines, false);
            return;
        }
        for (var c = At(x, y); c != null; c = c.Holder)
        {
            if (Scrolls(c))
            {
                await ScrollAsync(c, false, lines, false);
                return;
            }
        }
    }

    /// <summary>Whether the wheel has something to scroll in a control itself.</summary>
    internal static bool Scrolls(FormControl c) => c.Rows != null && c.Edit == null || c.Edit is { IsMultiLine: true } || c.View is { ScrollHeight: > 0, ScrollBars: 2 or 3 };
}
