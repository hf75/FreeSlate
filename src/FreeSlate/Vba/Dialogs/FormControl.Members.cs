using FreeSlate.Vba.Forms;

namespace FreeSlate.Vba.Dialogs;

// What programs do with a control that is more than a value of its own.
sealed partial class FormControl
{
    /// <summary>Whether it was in the dialog from the beginning: programs may only take out what they put in.</summary>
    internal bool IsDesigned { get; set; }

    /// <summary>Changes something the size of the control may follow from.</summary>
    internal void Fit(Action change)
    {
        change();
        Fitted();
        Show();
    }

    /// <summary>The size follows what the control shows where it is told to (AutoSize), and the height of a text box or a list its lines (IntegralHeight).</summary>
    internal void Fitted()
    {
        if (IsMade || !IsDesigned)
            FormSizes.Fit(this);
    }

    internal void ChangeFont(Action<VbaFont> change)
    {
        change(Font);
        FontChanged("");
    }

    /// <summary>"Label1.Font = …": another font, or the name of one.</summary>
    internal void TakeFont(VbaValue value)
    {
        if (value.As<VbaFont>() is { } font)
            SetFont(font);
        else
            ChangeFont(f => f.Name = Region.ToText(value));
    }

    /// <summary>The control that holds it: the dialog's object, a frame, a page; the multipage of a page.</summary>
    internal VbaObject? ParentObject => Holder is { Kind: VbaControlKind.Form } ? (Holder.Dialog?.Instance as VbaObject ?? Holder) : Holder ?? Site.Outside;

    /// <summary>The value a control stands for: that of its default member (measured for every kind).</summary>
    internal VbaValue BoundValue => Kind switch
    {
        VbaControlKind.Image => throw VbaErrors.Raise(438),
        VbaControlKind.Frame => new ControlsObject(this),
        VbaControlKind.TabStrip => new TabsObject(this),
        VbaControlKind.MultiPage => new PagesObject(this),
        _ => Value,
    };

    internal void Rename(string name)
    {
        // A name another control has is refused, that of one of the module's own cannot be changed (measured with a control put in: any text will do).
        if (Dialog is { } dialog && dialog.Root.All.Any(c => c != this && c.Kind != VbaControlKind.Page && c.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) && name.Length > 0)
            throw FormErrors.Raise(FormErrors.BadArgument);
        Name = name;
        if (Tab != null)
            Tab.Name = name;
    }

    /// <summary>The button the Enter key means: there is one, the last that was told so.</summary>
    internal void SetDefault(bool value)
    {
        if (value && Dialog != null)
        {
            foreach (var other in Dialog.Root.All.Where(c => c.IsDefault).ToList())
                (other.IsDefault, _) = (false, 0);
        }
        IsDefault = value;
        Show();
    }

    internal void SetCancel(bool value)
    {
        if (value && Dialog != null)
        {
            foreach (var other in Dialog.Root.All.Where(c => c.IsCancel).ToList())
                other.IsCancel = false;
        }
        IsCancel = value;
    }

    /// <summary>Shows or hides it. One that has the focus loses it to the next (measured).</summary>
    internal async ValueTask SetVisibleAsync(bool value)
    {
        if (value == IsVisible)
            return;
        IsVisible = value;
        if (Tab != null)
            Tab.IsVisible = value;
        Show();
        if (!value && Dialog is { } dialog)
            await dialog.LoseAsync(this);
    }

    internal async ValueTask SetEnabledAsync(bool value)
    {
        if (value == IsEnabled)
            return;
        IsEnabled = value;
        if (Tab != null)
            Tab.IsEnabled = value;
        Show();
        if (!value && Kind != VbaControlKind.Form && Dialog is { } dialog)
            await dialog.LoseAsync(this);
    }

    internal ValueTask MoveAsync(VbaArguments a) => PlaceAsync(a.Has(0) ? Measure(a.Region.ToDouble(a[0])) : X, a.Has(1) ? Measure(a.Region.ToDouble(a[1])) : Y,
        a.Has(2) ? Measure(a.Region.ToDouble(a[2]), true) : Width, a.Has(3) ? Measure(a.Region.ToDouble(a[3]), true) : Height);

    /// <summary>Puts it in front of the controls beside it, or behind them.</summary>
    internal void Reorder(bool back)
    {
        if (Holder is not { } holder || Kind == VbaControlKind.Page)
            return;
        holder.Controls.Remove(this);
        holder.Controls.Insert(back ? 0 : holder.Controls.Count, this);
        holder.Show();
    }

    /// <summary>Numbers the controls as they stand: from above, those beside each other from the left.</summary>
    internal void OrderByPlace()
    {
        var order = Controls.Where(c => c.HasTabIndex).OrderBy(c => c.Y).ThenBy(c => c.X).ToList();
        for (var i = 0; i < order.Count; i++)
            order[i].TabIndex = i;
    }

    /// <summary>
    /// A new control as Controls.Add makes one, with the sizes and looks MSForms gives them (measured, one of each kind). Without a name it gets one of its kind and
    /// a number.
    /// </summary>
    internal static FormControl Fresh(FormControl holder, VbaControlKind kind, string? name)
    {
        var control = new FormControl(holder.Site, kind) { Name = name ?? FreeName(holder, kind), IsMade = true };
        var (width, height) = kind switch
        {
            VbaControlKind.CommandButton => (72, 24),
            VbaControlKind.ListBox or VbaControlKind.Image => (72, 72),
            VbaControlKind.CheckBox or VbaControlKind.OptionButton => (108, 18),
            VbaControlKind.ToggleButton => (36, 40),
            VbaControlKind.ScrollBar => (12.75, 63.8),
            VbaControlKind.SpinButton => (12.75, 25.5),
            VbaControlKind.Frame => (216, 144),
            VbaControlKind.TabStrip or VbaControlKind.MultiPage => (144, 108),
            _ => (72.0, 18.0),
        };
        (control.Width, control.Height) = (Measure(width), Measure(height));
        if (control.Edit != null || control.Rows != null || kind is VbaControlKind.CheckBox or VbaControlKind.OptionButton)
            (control.SpecialEffect, control.BackColor, control.ForeColor) = kind is VbaControlKind.CheckBox or VbaControlKind.OptionButton ? (2, ButtonFace, ButtonText) : (2, WindowColor, WindowText);
        if (kind is VbaControlKind.CommandButton or VbaControlKind.ToggleButton)
            control.TextAlign = 2;
        control.WordWrap = kind is VbaControlKind.Label or VbaControlKind.TextBox or VbaControlKind.RefEdit or VbaControlKind.CheckBox or VbaControlKind.OptionButton;
        if (kind == VbaControlKind.Image)
            control.BorderStyle = 1;
        if (kind is VbaControlKind.ScrollBar or VbaControlKind.SpinButton)
            (control.BackColor, control.Bar!.Max) = (ButtonFace, kind == VbaControlKind.ScrollBar ? 32767 : 100);
        if (kind == VbaControlKind.Frame)
            (control.SpecialEffect, control.BorderColor) = (3, ButtonText);
        if (kind == VbaControlKind.ComboBox)
            control.Edit!.ShowDropButtonWhen = 2;
        if (holder.Dialog is { } dialog)
            control.Number = dialog.NextNumber();
        if (control.Tabs is { } tabs)
        {
            for (var i = 0; i < 2; i++)
                tabs.Insert(null, null, i);
        }
        control.Before = (0, 0, control.Width, control.Height);
        return control;
    }

    static string FreeName(FormControl holder, VbaControlKind kind)
    {
        var top = holder;
        while (top.Holder is { } above)
            top = above;
        for (var number = 1; ; number++)
        {
            var name = kind + number.ToString(System.Globalization.CultureInfo.InvariantCulture);
            if (!top.All.Any(c => c.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
                return name;
        }
    }

    /// <summary>A page of a multipage that a program puts in.</summary>
    internal static FormControl FreshPage(FormTab tab, FormControl owner)
    {
        var page = new FormControl(owner.Site, VbaControlKind.Page) { Holder = owner, Tab = tab, Name = tab.Name, Caption = tab.Caption, IsMade = true };
        if (owner.Dialog is { } dialog)
            page.Number = dialog.NextNumber();
        return page;
    }
}
