using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba.Dialogs;

/// <summary>The keys by the numbers of Windows, as programs are told them.</summary>
static class FormKeys
{
    internal const int Back = 8, Tab = 9, Return = 13, Escape = 27, Space = 32, PageUp = 33, PageDown = 34, End = 35, Home = 36, Left = 37, Up = 38, Right = 39, Down = 40, Insert = 45, Delete = 46, F4 = 115;
}

// What the keys do. The order of events and where the focus goes was measured with tests/corpus/xlsx/questions/vba/vbaforms/05-keys.bas, 07-texts.bas and 12-boxes.bas.
sealed partial class Dialog
{
    /// <summary>The button or box the space bar holds down: it is clicked when the bar goes up.</summary>
    FormControl? spaceOn;

    /// <summary>The option button the arrow keys went to: it is turned on when the key goes up (measured).</summary>
    FormControl? arrivedAt;

    /// <summary>The program took the key away (KeyCode = 0): what it types does not come either.</summary>
    bool isTaken;

    /// <summary>What was typed to find a row by its first letters.</summary>
    string sought = "";

    /// <summary>KeyDown, which may make another key of it or none, and what the key does.</summary>
    internal async ValueTask KeyAsync(int key, FormModifiers modifiers)
    {
        isTaken = false;
        key = await TellAsync(Focus ?? Root, "KeyDown", key, modifiers);
        if (key == 0)
            isTaken = true;
        else if (IsLoaded && IsVisible)
            await UseAsync(key, modifiers);
    }

    static async ValueTask<int> TellAsync(FormControl control, string name, int key, FormModifiers modifiers)
    {
        var code = new ReturnValue(ReturnValue.OfInteger, VbaValue.Integer((short)key));
        await control.RaiseAsync(name, code, VbaValue.Integer((short)modifiers));
        return code.Number;
    }

    async ValueTask UseAsync(int key, FormModifiers modifiers)
    {
        var (shift, ctrl) = ((modifiers & FormModifiers.Shift) != 0, (modifiers & FormModifiers.Control) != 0);
        if ((modifiers & FormModifiers.Alt) != 0)
        {
            if (key is FormKeys.Up or FormKeys.Down && Focus is { Rows: not null, Edit: not null } box)
                await DropAsync(box);
            else if (key == FormKeys.F4)
                await UnloadAsync(0);
            else if (key is >= '0' and <= 'Z')
                await LetterAsync((char)key);
            return;
        }
        if (Focus is { } control && await OwnUseAsync(control, key, shift, ctrl))
            return;
        switch (key)
        {
            // On a sheet these are the control's alone.
            case FormKeys.Tab or FormKeys.Return or FormKeys.Escape or FormKeys.Left or FormKeys.Right or FormKeys.Up or FormKeys.Down when Document != null:
                break;
            case FormKeys.Tab when ctrl && Focus is { } inside && Around(inside) is { } strip:
                if (strip.Tabs!.Next(shift ? -1 : 1) is { } next)
                    await strip.Tabs.GoAsync(next);
                break;
            case FormKeys.Tab:
                await GoOnAsync(shift);
                break;
            case FormKeys.Return:
                if (!await PushAsync(c => c.IsDefault))
                    await GoOnAsync(shift);
                break;
            case FormKeys.Escape:
                if (await PushAsync(c => c.IsCancel))
                    break;
                if (Focus is { Edit: { } edit, Rows: null, IsLocked: false } && edit.Text != edit.Kept)
                    await edit.SetAsync(edit.Kept);
                else
                    await PressedAsync(Focus ?? Root, (char)FormKeys.Escape);
                break;
            case FormKeys.Back:
                await PressedAsync(Focus ?? Root, (char)FormKeys.Back);
                break;
            case >= 'A' and <= 'Z' when ctrl && Focus != null:
                // Letters with Ctrl are told as the signs 1 to 26.
                await PressedAsync(Focus, (char)(key - 'A' + 1));
                break;
            // A frame that has the keys itself keeps them (measured).
            case FormKeys.Left or FormKeys.Right or FormKeys.Up or FormKeys.Down when Focus is { Kind: not VbaControlKind.Frame } from && Neighbor(from, key) is { } beside:
                if (await FocusAsync(beside) && from.Kind == VbaControlKind.OptionButton && Focus is { Kind: VbaControlKind.OptionButton } option)
                    arrivedAt = option;
                break;
            case FormKeys.Up or FormKeys.Down when Focus is { Edit: { } text, Rows: null }:
                // Where there is no control in that direction the selection goes back to the caret (measured).
                text.Go(text.Caret, false);
                break;
        }
    }

    /// <summary>The Tab key: on to the next control, or back.</summary>
    async ValueTask GoOnAsync(bool backward)
    {
        if ((Focus is { } from ? Next(from, backward) : FirstIn(Root)) is { } next)
            await FocusAsync(next, true);
    }

    /// <summary>The multipage or tab strip whose tabs Ctrl and Tab go through: the one with the focus or around it.</summary>
    static FormControl? Around(FormControl control)
    {
        for (var c = control; c != null; c = c.Holder)
        {
            if (c.Tabs != null)
                return c;
        }
        return null;
    }

    /// <summary>The default button for Enter and the cancel button for Esc: it gets the focus and is clicked.</summary>
    async ValueTask<bool> PushAsync(Func<FormControl, bool> isIt)
    {
        if (Root.All.FirstOrDefault(c => c.Kind == VbaControlKind.CommandButton && isIt(c) && c.IsReachable) is not { } button)
            return false;
        if (!button.TakesFocusOnClick || await FocusAsync(button))
            await button.RaiseAsync("Click");
        return true;
    }

    /// <summary>
    /// The control the arrow keys go to: the nearest in that direction of those beside it, and out of a frame where there is none in it (measured with buttons one below the
    /// other, and out of a frame to the box below it; one that stands lower but wholly to the side is not below, so the focus stays).
    /// </summary>
    static FormControl? Neighbor(FormControl from, int key)
    {
        for (var c = from; c.Holder is { } holder; c = holder.Kind == VbaControlKind.Page ? holder.Holder! : holder)
        {
            var area = FormSizes.InWindow(c);
            var (best, least) = ((FormControl?)null, long.MaxValue);
            foreach (var other in holder.Controls)
            {
                if (other == c || !other.TakesFocus || !other.TabStop || !other.IsReachable)
                    continue;
                var place = FormSizes.InWindow(other);
                long right = 2 * place.X + place.Width - 2 * area.X - area.Width, down = 2 * place.Y + place.Height - 2 * area.Y - area.Height;
                var (along, across) = key switch { FormKeys.Up => (-down, right), FormKeys.Down => (down, right), FormKeys.Left => (-right, down), _ => (right, down) };
                long room = key is FormKeys.Up or FormKeys.Down ? area.Width + place.Width : area.Height + place.Height;
                if (along <= 0 || Math.Abs(across) >= room)
                    continue;
                var distance = along + 2 * Math.Abs(across);
                if (distance < least)
                    (best, least) = (other, distance);
            }
            if (best != null)
                return best;
            if (holder.Kind == VbaControlKind.Form)
                break;
        }
        return null;
    }

    /// <summary>
    /// A letter together with Alt goes to the control that has it as its Accelerator, to the next one where several do: a label hands it on to the control behind it, a
    /// button and a box are clicked, a tab comes to the front (measured).
    /// </summary>
    async ValueTask LetterAsync(char letter)
    {
        bool Is(string accelerator) => accelerator.Length > 0 && char.ToUpperInvariant(accelerator[0]) == letter;

        var order = Order(Root).ToList();
        var at = Focus == null ? -1 : order.IndexOf(Focus);
        for (var i = 1; i <= order.Count; i++)
        {
            var control = order[(at + i) % order.Count];
            if (control.Kind == VbaControlKind.Page || !control.IsReachable)
                continue;
            if (control.Tabs?.Items.Find(t => Is(t.Accelerator) && t.IsShown && t.IsUsable) is { } tab)
            {
                if (await FocusAsync(control))
                    await control.Tabs.GoAsync(tab);
                return;
            }
            if (!Is(control.Accelerator))
                continue;
            if (!control.TakesFocus)
            {
                if (Next(control, false) is { } behind)
                    await FocusAsync(behind, true);
                return;
            }
            if (control.Kind == VbaControlKind.CommandButton && !control.TakesFocusOnClick || await FocusAsync(control, true))
            {
                if (control.Kind is VbaControlKind.CommandButton or VbaControlKind.CheckBox or VbaControlKind.OptionButton or VbaControlKind.ToggleButton)
                    await ClickAsync(control);
            }
            return;
        }
    }

    // ---------------------------------------------------------------- what the controls make of the keys

    /// <summary>What the control with the focus does with a key; false where it has no use for it.</summary>
    ValueTask<bool> OwnUseAsync(FormControl control, int key, bool shift, bool ctrl)
    {
        if (control.Tabs is { } tabs)
            return TurnAsync(tabs, key);
        if (control.Bar is { } bar)
            return BarKeyAsync(control, bar, key);
        if (control.Rows is { } rows)
            return control.Edit != null ? ComboKeyAsync(control, rows, key, shift, ctrl) : ListKeyAsync(control, rows, key, shift, ctrl);
        if (control.Edit is { } edit)
            return EditAsync(control, edit, key, shift, ctrl);
        switch (key)
        {
            case FormKeys.Space when control.Kind is VbaControlKind.CommandButton or VbaControlKind.CheckBox or VbaControlKind.OptionButton or VbaControlKind.ToggleButton:
                spaceOn = control;
                control.Show();
                return new(true);
            case FormKeys.Return when control.Kind == VbaControlKind.CommandButton:
                return PushedAsync(control);
        }
        return default;
    }

    async ValueTask<bool> PushedAsync(FormControl button)
    {
        await ClickAsync(button);
        return true;
    }

    /// <summary>The arrow keys go through the tabs, round at the ends: those along the row of tabs, the others do nothing (measured with tabs above).</summary>
    static async ValueTask<bool> TurnAsync(FormTabs tabs, int key)
    {
        if (key is not (FormKeys.Left or FormKeys.Right or FormKeys.Up or FormKeys.Down))
            return false;
        var step = tabs.Orientation >= 2 ? key switch { FormKeys.Up => -1, FormKeys.Down => 1, _ => 0 } : key switch { FormKeys.Left => -1, FormKeys.Right => 1, _ => 0 };
        if (step != 0 && tabs.Next(step) is { } tab)
            await tabs.GoAsync(tab);
        return true;
    }

    /// <summary>Measured: down and to the right go on in a scroll bar, and back in a spin button, whose arrow above is more.</summary>
    static async ValueTask<bool> BarKeyAsync(FormControl control, FormBar bar, int key)
    {
        if (control.Kind == VbaControlKind.SpinButton)
        {
            if (key is not (FormKeys.Left or FormKeys.Right or FormKeys.Up or FormKeys.Down))
                return false;
            await bar.SpinAsync(bar.IsHorizontal ? key is FormKeys.Right or FormKeys.Up : key is FormKeys.Up or FormKeys.Left);
            return true;
        }
        switch (key)
        {
            case FormKeys.Left or FormKeys.Up:
                await bar.StepAsync(false, false);
                return true;
            case FormKeys.Right or FormKeys.Down:
                await bar.StepAsync(true, false);
                return true;
            case FormKeys.PageUp or FormKeys.PageDown:
                await bar.StepAsync(key == FormKeys.PageDown, true);
                return true;
            case FormKeys.Home or FormKeys.End:
                await bar.GoAsync(key == FormKeys.Home ? bar.Min : bar.Max);
                return true;
        }
        return false;
    }

    /// <summary>
    /// A list box: the arrows, a page, the ends. Each choice is updated at once (measured: Change, Click, BeforeUpdate, AfterUpdate, then KeyUp). Where several rows can be chosen,
    /// the keys move the row with the dotted line: with single clicks to choose (MultiSelect 1) alone, the space bar choosing; with 2 it is chosen as it goes, Shift from
    /// the row chosen last on.
    /// </summary>
    async ValueTask<bool> ListKeyAsync(FormControl control, FormRows rows, int key, bool shift, bool ctrl)
    {
        var count = rows.Items.Count;
        var page = Math.Max(1, rows.Seen - 1);
        // Where no row is chosen the keys start from the first (measured: the first Down chooses the second row).
        var at = Math.Max(0, rows.Index);
        var to = key switch
        {
            FormKeys.Up => at - 1,
            FormKeys.Down => at + 1,
            FormKeys.PageUp => at - page,
            FormKeys.PageDown => at + page,
            FormKeys.Home => 0,
            FormKeys.End => count - 1,
            FormKeys.Space => at,
            _ => int.MinValue,
        };
        if (to == int.MinValue)
        {
            if (key is not (FormKeys.Left or FormKeys.Right))
                return false;
            await ScrollAsync(control, true, key == FormKeys.Right ? 1 : -1, false);
            return true;
        }
        if (count == 0 || control.IsLocked)
            return true;
        to = Math.Clamp(to, 0, count - 1);
        switch (rows.MultiSelect)
        {
            case 0:
                if (key == FormKeys.Space)
                    return true;
                await rows.GoAsync(to);
                await control.UpdateAsync();
                break;
            case 1 when key == FormKeys.Space:
                // The key chooses the row and types nothing (measured).
                isTaken = true;
                await rows.SelectAsync(to, !rows.Items[to].IsSelected);
                break;
            case 1:
                rows.MoveTo(to);
                break;
            default:
                // Ctrl makes no difference to the keys here, and the space bar does nothing (measured).
                if (key != FormKeys.Space)
                    await rows.ExtendAsync(to, shift, false);
                break;
        }
        return true;
    }

    /// <summary>
    /// A combo box: the arrows and pages go through its rows, whether its list is open or not, and at the first or last one on to the next control (measured); F4 opens and closes
    /// the list, Enter and Esc close it.
    /// </summary>
    async ValueTask<bool> ComboKeyAsync(FormControl control, FormRows rows, int key, bool shift, bool ctrl)
    {
        var isOpen = Dropped == control;
        switch (key)
        {
            case FormKeys.F4:
                await DropAsync(control);
                return true;
            case FormKeys.Return or FormKeys.Escape when isOpen:
                await CloseListAsync();
                return true;
            case FormKeys.Up or FormKeys.Down or FormKeys.PageUp or FormKeys.PageDown:
            case FormKeys.Home or FormKeys.End when rows.Style == 2:
                break;
            case FormKeys.Back when rows.Style == 2:
                // Measured: back to the first row, with Change alone.
                if (!control.IsLocked && rows.Items.Count > 0 && rows.Index != 0)
                    await rows.ChooseAsync(0, null, false);
                return true;
            case FormKeys.Back when !ctrl && rows.MatchEntry == 1 && control.Edit is { Start: > 0 } edit && edit.End == edit.Text.Length:
                // What was added goes together with the last letter of what was written, and the rest is gone on with again.
                if (!control.IsLocked)
                    await FillInAsync(control, edit, rows, edit.Text[..edit.Ahead(edit.Start)], edit.Ahead(edit.Start));
                return true;
            default:
                return rows.Style != 2 && await EditAsync(control, control.Edit!, key, shift, ctrl);
        }
        var (last, page) = (rows.Items.Count - 1, Math.Max(1, rows.Seen - 1));
        if (key == FormKeys.Up && rows.Index <= 0 || key == FormKeys.Down && rows.Index >= last)
            return false;
        var to = key switch { FormKeys.Up => rows.Index - 1, FormKeys.Down => rows.Index + 1, FormKeys.PageUp => rows.Index - page, FormKeys.PageDown => rows.Index + page, FormKeys.Home => 0, _ => last };
        if (control.IsLocked || last < 0)
            return true;
        await rows.ChooseAsync(Math.Clamp(to, 0, last));
        // The caret stands before the text (measured: Shift and Home then leave all of it selected).
        control.Edit!.Select(control.Edit.Text.Length, 0);
        Follow(control);
        return true;
    }

    /// <summary>A text box and the text of a combo box: the caret, deleting, the clipboard.</summary>
    async ValueTask<bool> EditAsync(FormControl control, FormText edit, int key, bool shift, bool ctrl)
    {
        var canWrite = !control.IsLocked;
        switch (key)
        {
            case FormKeys.Left:
                edit.Go(ctrl ? edit.Word(edit.Caret, false) : edit.Start != edit.End && !shift ? edit.Start : edit.Ahead(edit.Caret), shift);
                return true;
            case FormKeys.Right:
                edit.Go(ctrl ? edit.Word(edit.Caret, true) : edit.Start != edit.End && !shift ? edit.End : edit.After(edit.Caret), shift);
                return true;
            case FormKeys.Home:
                edit.Go(ctrl ? 0 : edit.Lines[edit.CaretLine].Start, shift);
                return true;
            case FormKeys.End:
                edit.Go(ctrl ? edit.Text.Length : edit.Lines[edit.CaretLine].End, shift, isLineEnd: !ctrl);
                return true;
            case FormKeys.Up or FormKeys.Down or FormKeys.PageUp or FormKeys.PageDown when edit.IsMultiLine:
                edit.GoLines((key is FormKeys.Up or FormKeys.PageUp ? -1 : 1) * (key is FormKeys.PageUp or FormKeys.PageDown ? Math.Max(1, edit.LinesSeen - 1) : 1), shift);
                return true;
            case FormKeys.PageUp or FormKeys.PageDown:
                return true;
            case FormKeys.Back:
                if (canWrite)
                    await edit.DeleteAsync(ctrl ? edit.Word(edit.Caret, false) : edit.Ahead(edit.Caret));
                return true;
            case FormKeys.Delete when shift:
                await CutAsync(control, edit);
                return true;
            case FormKeys.Delete:
                if (canWrite)
                    await edit.DeleteAsync(ctrl ? edit.Word(edit.Caret, true) : edit.After(edit.Caret));
                return true;
            case FormKeys.Insert when shift:
            case 'V' when ctrl:
                await PasteAsync(control);
                return true;
            case FormKeys.Insert or 'C' when ctrl:
                await CopyAsync(control);
                return true;
            case 'X' when ctrl:
                await CutAsync(control, edit);
                return true;
            case 'A' when ctrl:
                edit.Select(0, edit.Text.Length);
                return true;
            case 'Z' when ctrl:
                if (canWrite)
                    await edit.UndoAsync();
                return true;
            // Measured: Enter writes a line's end without KeyPress, with Ctrl or Shift also where it would lead to the next control; Tab tells it before, but not with Ctrl.
            case FormKeys.Return when edit.IsMultiLine && (edit.EnterKeyBehavior || ctrl || shift):
                if (canWrite)
                    await edit.WriteAsync("\r\n", false);
                return true;
            case FormKeys.Tab when edit.IsMultiLine && edit.TabKeyBehavior:
                isTaken = true;
                if ((ctrl || await PressedAsync(control, '\t') == '\t') && canWrite)
                    await edit.WriteAsync("\t", true);
                return true;
        }
        return false;
    }

    // ---------------------------------------------------------------- the clipboard

    internal async ValueTask CopyAsync(FormControl control)
    {
        if (control.Edit is { CopiedText: { Length: > 0 } text })
            await all.Machine.Host.WriteClipboard(text);
    }

    internal async ValueTask CutAsync(FormControl control, FormText edit)
    {
        if (edit.Start == edit.End)
            return;
        await CopyAsync(control);
        if (!control.IsLocked)
            await edit.DeleteAsync(edit.Caret);
    }

    internal async ValueTask PasteAsync(FormControl control)
    {
        if (!control.IsLocked && control.Edit is { } edit && await all.Machine.Host.ReadClipboard() is { Length: > 0 } text)
            await edit.WriteAsync(edit.IsMultiLine ? text.ReplaceLineEndings("\r\n") : text, false);
    }

    // ---------------------------------------------------------------- typing

    /// <summary>KeyPress: the letter the program makes of the one typed, 0 for none.</summary>
    static async ValueTask<char> PressedAsync(FormControl control, char letter)
    {
        var code = new ReturnValue(ReturnValue.OfInteger, VbaValue.Integer((short)letter));
        await control.RaiseAsync("KeyPress", code);
        return (char)code.Number;
    }

    /// <summary>Letters are typed: KeyPress for each, then what the control does with it.</summary>
    internal async ValueTask TextAsync(string text)
    {
        if (isTaken)
            return;
        foreach (var typed in text)
        {
            if (!IsLoaded || !IsVisible)
                return;
            var control = Focus ?? Root;
            var letter = await PressedAsync(control, typed);
            if (letter < ' ' || control.IsLocked || !IsLoaded || Focus != control)
                continue;
            if (control.Rows is { } rows)
                await FindAsync(control, rows, letter);
            else if (control.Edit is { } edit && await edit.WriteAsync(letter.ToString(), true) && edit.AutoTab && edit.MaxLength > 0 && edit.Told(edit.Text.Length) >= edit.MaxLength)
            {
                // Measured: the box sends itself the Tab key.
                await TellAsync(control, "KeyUp", 0, 0);
                await KeyAsync(FormKeys.Tab, 0);
            }
        }
    }

    /// <summary>
    /// A letter in a list or a combo box. By the first letter (MatchEntry 0) it goes to the next row that begins with it; by all that was typed (1) to the first that begins with
    /// that, a letter that fits nowhere counting for nothing (measured in a box to choose from: "t", "t", "w" leads to "two"); 2 looks for nothing.
    /// </summary>
    async ValueTask FindAsync(FormControl control, FormRows rows, char letter)
    {
        var edit = control.Edit;
        if (edit != null && rows.Style != 2)
        {
            await CompleteAsync(control, edit, rows, letter);
            return;
        }
        if (rows.MatchEntry == 2)
            return;
        var row = -1;
        if (rows.MatchEntry == 1)
        {
            var isLonger = sought.Length > 0 && rows.Index >= 0 && rows.TextOfRow(rows.Index).StartsWith(sought, StringComparison.OrdinalIgnoreCase);
            row = isLonger ? rows.Beginning(sought + letter, 0) : -1;
            if (row >= 0)
                sought += letter;
            else if (!isLonger && (row = rows.Beginning(letter.ToString(), 0)) >= 0)
                sought = letter.ToString();
        }
        else
            row = rows.Beginning(letter.ToString(), rows.Index + 1);
        if (row < 0)
            return;
        if (edit == null)
        {
            if (rows.MultiSelect != 0)
            {
                rows.MoveTo(row);
                return;
            }
            await rows.GoAsync(row);
            await control.UpdateAsync();
            return;
        }
        // Measured: another row raises Change alone, a letter more of the same row Click alone.
        if (row == rows.Index)
            await control.RaiseAsync("Click");
        else
            await rows.ChooseAsync(row, null, false);
        edit.Select(0, edit.Text.Length);
        Follow(control);
    }

    /// <summary>A letter in a combo box to write in: the text goes on with the row that begins so, what was added being selected so that the next letter replaces it.</summary>
    async ValueTask CompleteAsync(FormControl control, FormText edit, FormRows rows, char letter)
    {
        if (rows.MatchEntry == 0)
        {
            // By the first letter: the next row that begins with it, else the letter is written.
            var next = rows.Beginning(letter.ToString(), rows.Index + 1);
            if (next >= 0)
            {
                await rows.ChooseAsync(next, null, rows.Index >= 0);
                edit.Select(0, edit.Text.Length);
                Follow(control);
                return;
            }
        }
        var text = string.Concat(edit.Text.AsSpan(0, edit.Start), letter.ToString(), edit.Text.AsSpan(edit.End));
        if (edit.MaxLength <= 0 || text.Length <= edit.MaxLength)
            await FillInAsync(control, edit, rows, text, edit.Start + 1);
    }

    /// <summary>
    /// The text as it is written, gone on with to the end of a row that begins so. Measured with "Apple", "Apricot": "a" gives "Apple" with Change alone, "ap" nothing new, "apr" Change
    /// and Click for "Apricot", "aprq" a text of its own, and going back from there "Apricot" again.
    /// </summary>
    async ValueTask FillInAsync(FormControl control, FormText edit, FormRows rows, string text, int at)
    {
        var row = text.Length > 0 && at == text.Length && rows.MatchEntry == 1 ? rows.Beginning(text, 0) : -1;
        if (row < 0)
            await rows.WriteAsync(text, at, at);
        else
        {
            var whole = rows.TextOfRow(row);
            await rows.ChooseAsync(row, whole, at > 1);
            // The caret stands behind what was typed, the other end of the selection at the end (measured: Shift and Home then take the whole text).
            edit.Select(whole.Length, Math.Min(at, whole.Length));
        }
        Follow(control);
    }

    /// <summary>The open list shows the row the box has.</summary>
    void Follow(FormControl control)
    {
        if (Dropped != control)
            return;
        DroppedRow = control.Rows!.Index;
        Window.Touch(control);
    }

    // ---------------------------------------------------------------- letting go

    /// <summary>A key goes up. The control with the focus by then hears it, and what it held down is clicked (measured: after KeyUp).</summary>
    internal async ValueTask KeyUpAsync(int key, FormModifiers modifiers)
    {
        var (held, arrived) = (spaceOn, arrivedAt);
        (spaceOn, arrivedAt) = (null, null);
        await TellAsync(Focus ?? Root, "KeyUp", key, modifiers);
        if (!IsLoaded || !IsVisible)
            return;
        if (held != null && held == Focus)
        {
            held.Show();
            await ClickAsync(held);
        }
        else if (arrived != null && arrived == Focus)
            await ClickAsync(arrived);
    }
}
