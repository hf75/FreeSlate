namespace FreeSlate.Vba.Dialogs;

// What a control holds, how it gets another value, and what happens then: the control's Change and Click, and later the update with its two events.
sealed partial class FormControl
{
    /// <summary>Whether a check box, an option button or a toggle button is on; null for neither on nor off.</summary>
    bool? state = false;

    internal bool? State => state;

    internal bool IsTripleState;

    /// <summary>
    /// Whether the value changed since the control was last updated, by the user or a program: when the focus leaves the control, or at once after a click,
    /// the cell it is bound to gets the value, and BeforeUpdate and AfterUpdate are raised.
    /// </summary>
    internal bool IsChanged { get; set; }

    internal VbaValue Value => Kind switch
    {
        VbaControlKind.TextBox or VbaControlKind.RefEdit => Edit!.Text,
        VbaControlKind.ComboBox => Rows!.ComboValue,
        VbaControlKind.ListBox => Rows!.Value,
        VbaControlKind.CheckBox or VbaControlKind.OptionButton or VbaControlKind.ToggleButton => state,
        VbaControlKind.ScrollBar or VbaControlKind.SpinButton => Bar!.Value,
        VbaControlKind.TabStrip or VbaControlKind.MultiPage => Tabs!.Index,
        VbaControlKind.CommandButton => false,
        VbaControlKind.Label => Caption,
        _ => VbaValue.Empty,
    };

    /// <summary>Gives the control a value as a program does.</summary>
    internal ValueTask SetValueAsync(VbaValue value)
    {
        switch (Kind)
        {
            case VbaControlKind.TextBox or VbaControlKind.RefEdit:
                return Edit!.SetAsync(Written(value));
            case VbaControlKind.ComboBox:
                return Rows!.SetComboValueAsync(value);
            case VbaControlKind.ListBox:
                return Rows!.SetValueAsync(value);
            case VbaControlKind.CheckBox or VbaControlKind.OptionButton or VbaControlKind.ToggleButton:
                return ChooseAsync(StateOf(value));
            case VbaControlKind.ScrollBar or VbaControlKind.SpinButton:
                return Bar!.SetAsync(Region.ToLong(value));
            case VbaControlKind.TabStrip or VbaControlKind.MultiPage:
                return Tabs!.SetAsync(Region.ToLong(value));
            case VbaControlKind.CommandButton:
                // A program presses the button by setting its value.
                return Region.ToBoolean(value) ? RaiseAsync("Click") : default;
            default:
                Caption = Region.ToText(value);
                Fitted();
                Show();
                return default;
        }
    }

    internal VbaRegion Region => Site.Machine?.Region ?? VbaRegion.Current;

    /// <summary>A value as the text of a text box: Null and Empty are no text.</summary>
    internal string Written(VbaValue value)
    {
        if (value.AsObject is { } holder)
            value = holder.GetDefault();
        return value.IsNull || value.IsEmpty || value.IsMissing ? "" : value.IsArray ? throw FormErrors.Raise(FormErrors.BadType) : Region.ToText(value);
    }

    /// <summary>
    /// What a value makes of a check box: numbers other than 0 and 1 or -1, and texts that are neither a number nor "True" and "False", make it neither on nor off
    /// (measured: 5, "x", "", Empty and Null do).
    /// </summary>
    bool? StateOf(VbaValue value)
    {
        if (value.AsObject is { } holder)
            value = holder.GetDefault();
        if (value.kind == VbaKind.String)
        {
            var text = value.Characters;
            if (text.Equals("True", StringComparison.OrdinalIgnoreCase) || text.Equals("False", StringComparison.OrdinalIgnoreCase))
                return text.Length == 4;
            if (!double.TryParse(text, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var number))
                return null;
            value = number;
        }
        if (value.IsNull || value.IsEmpty || value.IsArray || value.IsMissing)
            return null;
        return Region.ToDouble(value) switch { 0 => false, 1 or -1 => true, _ => null };
    }

    /// <summary>
    /// Turns a check box, an option button or a toggle button on, off, or to neither. Measured: Change, then Click; an option button turned on first turns those of
    /// its group off, which raises their Change alone, as does turning it off.
    /// </summary>
    internal async ValueTask ChooseAsync(bool? to)
    {
        if (to == state)
            return;
        if (Kind == VbaControlKind.OptionButton && to == true && Holder != null)
        {
            foreach (var other in Holder.Controls.Where(c => c != this && IsBeside(c) && c.state != false).ToList())
            {
                other.state = false;
                other.Changed();
                // It is not updated when it is left (measured); the cell it is bound to is told with the update of the button that was turned on.
                other.IsChanged = false;
                await other.RaiseAsync("Change");
            }
        }
        state = to;
        Changed();
        await RaiseAsync("Change");
        if (Kind != VbaControlKind.OptionButton || to == true)
            await RaiseAsync("Click");
    }

    /// <summary>Whether an option button is one of the same group.</summary>
    bool IsBeside(FormControl other) => other.Kind == VbaControlKind.OptionButton && other.GroupName.Equals(GroupName, StringComparison.OrdinalIgnoreCase);

    /// <summary>The value is another one: the control is drawn again, and updated later.</summary>
    internal void Changed()
    {
        IsChanged = true;
        Show();
    }

    // ---------------------------------------------------------------- the update

    /// <summary>
    /// The new value becomes that of the cell the control is bound to; then come BeforeUpdate, which may refuse, and AfterUpdate (measured in this order: the
    /// sheet's Change comes before the control's BeforeUpdate). False where the program refused: the focus stays.
    /// </summary>
    internal async ValueTask<bool> UpdateAsync()
    {
        if (!IsChanged)
            return true;
        await WriteCellAsync();
        if (Kind == VbaControlKind.OptionButton && state == true && Holder != null)
        {
            foreach (var other in Holder.Controls.Where(c => c != this && IsBeside(c) && c.state == false).ToList())
                await other.WriteCellAsync();
        }
        var cancel = new ReturnValue(ReturnValue.OfBoolean, false);
        await RaiseAsync("BeforeUpdate", cancel);
        if (cancel.IsTrue)
            return false;
        IsChanged = false;
        if (Edit != null)
            Edit.Kept = Edit.Text;
        await RaiseAsync("AfterUpdate");
        return true;
    }

    /// <summary>Leaves the control: the update, then Exit, which may refuse too.</summary>
    internal async ValueTask<bool> LeaveAsync()
    {
        if (Rows is { IsMatchRequired: true, IsMatch: false } && Edit is { Text.Length: > 0 } && Site.Machine is { } machine)
        {
            // Measured: a box says "Invalid property value", and the control keeps the focus.
            try
            {
                await machine.Host.ShowMessage(new VbaMessage(FormErrors.Refused().Message, 0, "Microsoft Forms"));
            }
            catch (VbaException)
            {
                // A host that shows no messages: no macro asked for this one, and none has to hear of it.
            }
            return false;
        }
        if (!await UpdateAsync())
            return false;
        var cancel = new ReturnValue(ReturnValue.OfBoolean, false);
        await RaiseAsync("Exit", cancel);
        return !cancel.IsTrue;
    }

    // ---------------------------------------------------------------- cells

    /// <summary>Binds the control to a cell and takes its value over; error 380 where the text names no single cell. Without a text it is bound to none.</summary>
    internal async ValueTask BindAsync(string source)
    {
        if (source.Length > 0)
        {
            var value = (Site.Cells ?? throw FormErrors.Refused()).Read(source);
            CellSource = source;
            await ReadCellAsync(value);
        }
        CellSource = source;
    }

    /// <summary>Takes a cell's value over without any refusal: a text a number cannot be is left out.</summary>
    internal async ValueTask ReadCellAsync(VbaValue value)
    {
        try
        {
            isReading = true;
            await SetValueAsync(value.IsEmpty && Kind is VbaControlKind.ScrollBar or VbaControlKind.SpinButton ? 0 : value);
        }
        catch (VbaException)
        {
            // The control shows what it had.
        }
        finally
        {
            isReading = false;
        }
        IsChanged = false;
        if (Edit != null)
            Edit.Kept = Edit.Text;
    }

    bool isReading;

    /// <summary>Whether the cell is read or written now.</summary>
    internal bool IsReading => isReading;

    ValueTask WriteCellAsync() => CellSource.Length > 0 && !isReading && Site.Cells is { } cells ? cells.WriteAsync(CellSource, Kind == VbaControlKind.TextBox ? Edit!.Text : Value) : default;
}
