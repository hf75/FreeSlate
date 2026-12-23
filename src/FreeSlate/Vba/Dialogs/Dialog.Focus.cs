namespace FreeSlate.Vba.Dialogs;

// Which control has the keys, and how it changes: the order of Enter, Exit and the updates is that of Excel 16, measured with
// tests/corpus/xlsx/questions/vba/vbaforms/04-events.bas and 05-keys.bas.
sealed partial class FormControl
{
    /// <summary>
    /// For what holds controls the active one in it. It stays when the focus goes elsewhere: a frame that is entered again has its control still active, which so
    /// hears no Exit when the frame is left and no Enter when it is entered again (measured).
    /// </summary>
    internal FormControl? Active { get; set; }

    /// <summary>Whether it is the one with the keys.</summary>
    internal bool HasFocus => Dialog?.Focus == this;
}

sealed partial class Dialog
{
    /// <summary>The control with the keys: a frame only where nothing in it can have them, a multipage when its tabs do.</summary>
    internal FormControl? Focus { get; private set; }

    /// <summary>
    /// Gives a control the focus: on each level the active control is left and the next one entered. False where a program refused to leave, or went elsewhere
    /// meanwhile.
    /// </summary>
    /// <param name="target">The control that gets it, or a frame whose control does.</param>
    /// <param name="byKey">
    /// Whether the Tab key or a letter leads there: then the text of a box is selected as a whole (measured; not by the arrow keys, SetFocus and when the dialog is shown).
    /// </param>
    /// <param name="byProgram">Whether a program does it: what it wrote into the control before counts as updated with the next events (measured), else it is not told.</param>
    internal async ValueTask<bool> FocusAsync(FormControl target, bool byKey = false, bool byProgram = false)
    {
        while (target is { Kind: VbaControlKind.Frame } && (target.Active is { IsReachable: true } active ? active : FirstIn(target)) is { } inner)
            target = inner;
        if (Focus == target && Root.Active != null)
            return true;
        var path = new List<FormControl>();
        for (var c = target; c is { Kind: not VbaControlKind.Form }; c = c.Holder)
            path.Insert(0, c);
        var holder = Root;
        foreach (var next in path)
        {
            var old = holder.Active;
            if (old != next)
            {
                if (old != null && old.Kind != VbaControlKind.Page && !await old.LeaveAsync())
                    return false;
                if (!IsLoaded || next.Holder == null)
                    return false;
                holder.Active = next;
                var had = Focus;
                Focus = next.Kind == VbaControlKind.Page ? next.Holder : next;
                had?.Show();
                next.Show();
                if (next.Kind != VbaControlKind.Page)
                    await next.RaiseAsync("Enter");
                // What was changed in a frame is updated when the next control was entered already (measured).
                for (var c = old; c is { View: not null } or { Tabs: not null } && (c.Active ?? c.Tabs?.FrontPage) is { } inside; c = inside)
                    await inside.UpdateAsync();
                if (!IsLoaded || holder.Active != next)
                    return false;
            }
            holder = next;
        }
        // The tabs of a multipage have the keys though a control of its page is still active.
        var before = Focus;
        Focus = target;
        // The list of a combo box closes when the next control has the focus already (measured).
        if (Dropped != target)
            await CloseListAsync();
        before?.Show();
        target.Show();
        sought = "";
        // A box may keep what was selected in it before (EnterFieldBehavior).
        if (byKey && target.Edit is { } edit && target.EnterFieldBehavior == 0)
            edit.Select(0, edit.Text.Length);
        if (target.IsChanged && wasShown)
        {
            if (byProgram)
                all.Post(() => IsVisible && Focus == target ? Ignored(target.UpdateAsync()) : default);
            else
                target.IsChanged = false;
        }
        // In a list where several rows can be chosen one has the dotted line from then on (measured: ListIndex is 0).
        if (target.Rows is { MultiSelect: not 0, Index: < 0, Items.Count: > 0 } rows)
            rows.MoveTo(0);
        await RevealAsync(target);
        return true;
    }

    static async ValueTask Ignored(ValueTask<bool> task) => await task;

    /// <summary>What holds the control is scrolled as far as it takes to see it whole (measured).</summary>
    static async ValueTask RevealAsync(FormControl control)
    {
        for (var c = control; c.Holder is { } holder; c = holder)
        {
            if (holder.View is not { } view || view.ScrollWidth == 0 && view.ScrollHeight == 0)
                continue;
            var (width, height) = view.Inside;
            var left = Math.Min(Math.Max(view.ScrollLeft, c.X + c.Width - width), c.X);
            var top = Math.Min(Math.Max(view.ScrollTop, c.Y + c.Height - height), c.Y);
            if ((left, top) != (view.ScrollLeft, view.ScrollTop))
                await view.ScrollAsync(left, top, 8, 8);
        }
    }

    /// <summary>SetFocus: error 2110 for a control that cannot have it.</summary>
    internal async ValueTask SetFocusAsync(FormControl control)
    {
        if (!control.TakesFocus || !control.IsReachable)
            throw FormErrors.Raise(FormErrors.CannotFocus);
        await FocusAsync(control, byProgram: true);
    }

    async ValueTask EnterFirstAsync()
    {
        if (FirstIn(Root) is { } first)
            await FocusAsync(first);
    }

    /// <summary>A program turns to another page before the dialog is shown: where nothing else is active yet, the first control of the page is from then on (measured).</summary>
    internal async ValueTask EnterPageAsync(FormControl strip)
    {
        for (var c = strip; c.Holder is { } holder; c = holder)
        {
            if (holder.Active is { } active && active != c && c.Kind != VbaControlKind.Page)
                return;
        }
        await FocusAsync(strip.Tabs!.FrontPage is { } page && FirstIn(page) is { } first ? first : strip);
    }

    static FormControl? FirstIn(FormControl holder) => Stops(holder).FirstOrDefault();

    /// <summary>
    /// The controls the Tab key goes through, those in frames where the frame stands, those of a multipage's page behind its tabs. A frame stands for itself where
    /// nothing in it can have the focus.
    /// </summary>
    internal static IEnumerable<FormControl> Stops(FormControl holder)
    {
        foreach (var control in holder.Ordered)
        {
            if (!control.TakesFocus || !control.IsVisible || !control.IsEnabled)
                continue;
            if (control.Kind == VbaControlKind.Frame)
            {
                if (!control.TabStop)
                    continue;
                var isEmpty = true;
                foreach (var inner in Stops(control))
                {
                    isEmpty = false;
                    yield return inner;
                }
                if (isEmpty)
                    yield return control;
                continue;
            }
            // A multipage without tabs too (measured: it has the keys when the dialog is shown, and no control of its page is active).
            if (control.TabStop)
                yield return control;
            if (control.Tabs?.FrontPage is not { IsVisible: true, IsEnabled: true } page)
                continue;
            foreach (var inner in Stops(page))
                yield return inner;
        }
    }

    /// <summary>The holder whose controls the Tab key goes round in: the dialog, or a frame or page that keeps it (Cycle).</summary>
    FormControl Round(FormControl from)
    {
        for (var c = from.Holder; c != null; c = c.Holder)
        {
            if (c.View is { Cycle: 2 } && c.Kind != VbaControlKind.Form)
                return c;
        }
        return Root;
    }

    /// <summary>The control behind another one in the order of the Tab key, or before it, going round at the ends.</summary>
    internal FormControl? Next(FormControl from, bool backward)
    {
        var stops = Stops(Round(from)).ToList();
        if (stops.Count == 0)
            return null;
        var at = stops.IndexOf(from);
        if (at < 0)
        {
            // It is no stop itself, a label or one that is hidden by now: what comes behind it counts.
            var order = Order(Root).ToList();
            var place = order.IndexOf(from);
            at = backward ? stops.FindLastIndex(s => order.IndexOf(s) < place) : stops.FindIndex(s => order.IndexOf(s) > place);
            return stops[at < 0 ? backward ? stops.Count - 1 : 0 : at];
        }
        return stops[(at + (backward ? stops.Count - 1 : 1)) % stops.Count];
    }

    static IEnumerable<FormControl> Order(FormControl holder)
    {
        foreach (var control in holder.Kind == VbaControlKind.MultiPage ? holder.Controls : holder.Ordered)
        {
            yield return control;
            foreach (var inner in Order(control))
                yield return inner;
        }
    }

    /// <summary>A control can have the focus no longer: the next one gets it (measured with one that is disabled, hidden, taken out).</summary>
    internal async ValueTask LoseAsync(FormControl gone)
    {
        for (var c = Focus; c != null; c = c.Holder)
        {
            if (c != gone)
                continue;
            if (Next(gone, false) is { } next && !IsIn(next, gone))
                await FocusAsync(next);
            else
                Focus = null;
            return;
        }
    }

    static bool IsIn(FormControl? control, FormControl holder)
    {
        for (; control != null; control = control.Holder)
        {
            if (control == holder)
                return true;
        }
        return false;
    }

    /// <summary>A control is taken out of the dialog: it is left without another being entered (measured), then RemoveControl tells.</summary>
    internal async ValueTask RemoveAsync(FormControl control)
    {
        if (control.Holder is not { } holder)
            return;
        if (holder.Active == control)
        {
            await control.LeaveAsync();
            holder.Active = null;
        }
        if (IsIn(Focus, control))
            Focus = null;
        await holder.RaiseAsync("RemoveControl", control);
        holder.Take(control);
    }
}
